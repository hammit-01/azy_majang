# SMVATPDA3 : 매입매출 > 선택출고 재고 집계 > 본지점 01 > 조회 > 엑셀보내기
#  -Mode Daily (기본): <루트>\엑셀\yyyyMMdd_HHmm_마장재고.xlsx 저장 + 변경분 파일(_변경.xlsx)
#  -Mode Web         : 엑셀 파일 저장 없이 <루트>\웹\data.json 갱신 (8000 포트 사이트용)
# 화면 마우스/키보드를 쓰지 않고 창 메시지로만 조작합니다.
param([ValidateSet('Daily', 'Web')][string]$Mode = 'Daily')

$ErrorActionPreference = 'Stop'

# 경로는 모두 이 스크립트 위치 기준 (폴더를 옮겨도 그대로 동작)
#   <루트>\자동화\ (이 스크립트, 설정, 로그)   <루트>\웹\ (사이트)   <루트>\엑셀\ (저장 파일)
$Root     = Split-Path $PSScriptRoot -Parent
# 로그인 정보는 같은 폴더의 설정.json 에 둡니다 (GitHub에는 올리지 않음, 설정.example.json 참고)
$CfgFile  = Join-Path $PSScriptRoot '설정.json'
if (-not (Test-Path $CfgFile)) { throw "설정 파일이 없습니다: $CfgFile (설정.example.json 을 복사해 만드세요)" }
$Cfg      = Get-Content $CfgFile -Raw -Encoding UTF8 | ConvertFrom-Json
$UserId   = [string]$Cfg.UserId
$Password = [string]$Cfg.Password
$Branch   = if ($Cfg.Branch) { [string]$Cfg.Branch } else { '01' }
$ExePath  = if ($Cfg.ExePath) { [string]$Cfg.ExePath } else { 'C:\_SMVAT\Exe\SMVATPDA3.exe' }
$SaveDir  = Join-Path $Root '엑셀'
$null     = New-Item -ItemType Directory -Force $SaveDir
$LogFile  = Join-Path $PSScriptRoot '마장재고.log'
$SnapFile = Join-Path $PSScriptRoot '마장재고_직전자료.csv'   # 변경분 비교 기준 (직전 실행 자료)
$WebDir   = Join-Path $Root '웹'
$WebData  = Join-Path $WebDir 'data.json'
if ($Mode -eq 'Web') {
    # 매분 실행되므로 날짜별 로그로 나누고 7일 지난 로그는 삭제
    $LogFile = Join-Path $PSScriptRoot ('웹로그\마장재고_웹_{0}.log' -f (Get-Date -Format 'yyyyMMdd'))
    $null = New-Item -ItemType Directory -Force (Split-Path $LogFile)
    Get-ChildItem (Split-Path $LogFile) -Filter '*.log' | Where-Object LastWriteTime -lt (Get-Date).AddDays(-7) | Remove-Item -Force -ErrorAction SilentlyContinue
}

function Write-Log([string]$m) {
    $line = '{0} {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $m
    Add-Content -Path $LogFile -Value $line -Encoding UTF8
    Write-Output $line
}

Add-Type -AssemblyName Microsoft.VisualBasic
if (-not ('WinCtl' -as [type])) {
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices; using System.Collections.Generic;
public class WinCtl {
 [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
 public static void Restore(IntPtr h){ SendMessage(h,0x0112,(IntPtr)0xF120,IntPtr.Zero); }
 public delegate bool EP(IntPtr h, IntPtr l);
 [DllImport("user32.dll")] static extern bool EnumWindows(EP cb, IntPtr l);
 [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, EP cb, IntPtr l);
 [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
 [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
 [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
 [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
 [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
 [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, string l);
 [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, StringBuilder l);
 [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
 [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
 public struct RECT { public int L,T,R,B; }
 public class Info { public IntPtr H; public string Cls; public string Text; public int L,T,R,B; public bool Vis; }
 static Info Mk(IntPtr h){ var c=new StringBuilder(256); GetClassName(h,c,256); var t=new StringBuilder(512); GetWindowText(h,t,512); RECT r; GetWindowRect(h,out r); return new Info{H=h,Cls=c.ToString(),Text=t.ToString(),L=r.L,T=r.T,R=r.R,B=r.B,Vis=IsWindowVisible(h)}; }
 public static List<Info> Tops(uint pid){ var o=new List<Info>(); EnumWindows((h,l)=>{uint p; GetWindowThreadProcessId(h,out p); if(p==pid) o.Add(Mk(h)); return true;},IntPtr.Zero); return o; }
 public static List<Info> Kids(IntPtr parent){ var o=new List<Info>(); EnumChildWindows(parent,(h,l)=>{o.Add(Mk(h)); return true;},IntPtr.Zero); return o; }
 public static void SetText(IntPtr h,string s){ SendMessage(h,0x000C,IntPtr.Zero,s); }
 public static string GetText(IntPtr h){ var s=new StringBuilder(512); SendMessage(h,0x000D,(IntPtr)512,s); return s.ToString(); }
 public static void PressEnter(IntPtr h){ SendMessage(h,0x0100,(IntPtr)0x0D,(IntPtr)0x001C0001); SendMessage(h,0x0102,(IntPtr)0x0D,(IntPtr)0x001C0001); SendMessage(h,0x0101,(IntPtr)0x0D,unchecked((IntPtr)(int)0xC01C0001)); }
 public static void Click(IntPtr h){ PostMessage(h,0x00F5,IntPtr.Zero,IntPtr.Zero); }
 public static void ClickAt(IntPtr h,int x,int y){ IntPtr lp=(IntPtr)((y<<16)|(x&0xFFFF)); PostMessage(h,0x0200,IntPtr.Zero,lp); PostMessage(h,0x0201,(IntPtr)1,lp); System.Threading.Thread.Sleep(150); PostMessage(h,0x0202,IntPtr.Zero,lp); }
 public static void Close(IntPtr h){ PostMessage(h,0x0010,IntPtr.Zero,IntPtr.Zero); }
}
'@
}

function Wait-Until([scriptblock]$Cond, [int]$TimeoutSec, [string]$What) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($sw.Elapsed.TotalSeconds -lt $TimeoutSec) {
        $r = & $Cond
        if ($r) { return $r }
        Start-Sleep -Milliseconds 500
    }
    throw "시간 초과: $What"
}

function Get-Top([uint32]$ProcId, [string]$Cls) {
    [WinCtl]::Tops($ProcId) | Where-Object { $_.Cls -eq $Cls } | Select-Object -First 1
}

# 엑셀보내기로 만들어진(아직 저장 안 된) '재고집계' 통합문서 찾기
function Get-ExportBooks {
    $result = @()
    $seen = @{}
    $names = @()
    foreach ($p in (Get-Process EXCEL -ErrorAction SilentlyContinue)) {
        $t = $p.MainWindowTitle
        $i = $t.LastIndexOf(' - ')
        if ($i -ge 0) { $names += $t.Substring($i + 3).Trim() }
    }
    foreach ($n in $names) {
        try { $wb0 = [Microsoft.VisualBasic.Interaction]::GetObject($n) } catch { continue }
        try {
            foreach ($wb in $wb0.Application.Workbooks) {
                if ($seen.ContainsKey($wb.FullName)) { continue }
                $seen[$wb.FullName] = $true
                if ($wb.Path -eq '' -and $wb.Worksheets.Item(1).Name -eq '재고집계') { $result += , $wb }
            }
        } catch {}
    }
    , $result
}

function Fill-ProductColumns($ws, [int]$firstRow, [int]$lastRow) {
    $rng = $ws.Range("B${firstRow}:D${lastRow}")
    $v = $rng.Value2
    $n = $lastRow - $firstRow + 1
    $count = 0
    for ($i = 2; $i -le $n; $i++) {
        $name = $v[$i, 1]
        if ($null -eq $name -or ([string]$name).Trim() -eq '') {
            if ($null -ne $v[($i - 1), 1] -and ([string]$v[($i - 1), 1]).Trim() -ne '') {
                $v[$i, 1] = $v[($i - 1), 1]; $v[$i, 2] = $v[($i - 1), 2]; $v[$i, 3] = $v[($i - 1), 3]
                $count++
            }
        }
    }
    $rng.Value2 = $v
    $count
}

# 시트 정리: 1) 상품명 '관리 입금' 줄 삭제(합계 Box/Kg에서도 뺌)
#            2) 상품코드/번호/입고단가/입고금액/잔량금액/소비기한/잔여일수/지점명 열 삭제
#            3) 1~2행(제목, 기준일자) 삭제
# 엑셀보내기 원본 형식(3행 머리글, B열 상품명)을 전제로 함. 반환값: 로그용 합계 문자열
function Format-StockSheet($ws) {
    $norm = { param($s) ([string]$s) -replace '\s', '' }
    $u = $ws.UsedRange
    $last = $u.Row + $u.Rows.Count - 1
    $sumRow = $null
    for ($r = $last; $r -ge 4; $r--) { if ($ws.Cells.Item($r, 2).Text -like '*합*계*') { $sumRow = $r; break } }
    if (-not $sumRow) { throw '합계 줄을 찾지 못함' }

    # 머리글(3행) 위치 찾기. 잔량 Box는 두 번째 'Box'
    $hdr = @{}; $boxCols = @()
    for ($c = 1; $c -le $u.Column + $u.Columns.Count; $c++) {
        $h = & $norm $ws.Cells.Item(3, $c).Text
        if ($h -eq '') { continue }
        if ($h -eq 'Box') { $boxCols += $c } elseif (-not $hdr.ContainsKey($h)) { $hdr[$h] = $c }
    }
    $remBoxCol = if ($boxCols.Count -ge 2) { $boxCols[1] } else { $null }
    $remKgCol  = $hdr['잔량(Kg)']

    # 1) '관리 입금' 줄 삭제
    $removed = 0
    for ($r = $sumRow - 1; $r -ge 4; $r--) {
        if ((& $norm $ws.Cells.Item($r, 2).Text) -eq '관리입금') {
            foreach ($c in @($remBoxCol, $remKgCol)) {
                if ($c) { $ws.Cells.Item($sumRow, $c).Value2 = [double]$ws.Cells.Item($sumRow, $c).Value2 - [double]$ws.Cells.Item($r, $c).Value2 }
            }
            [void]$ws.Rows.Item($r).Delete()
            $sumRow--; $removed++
        }
    }

    $sumText = 'Box {0} / Kg {1} / 자료 {2}줄 (관리 입금 {3}줄 제외)' -f $ws.Cells.Item($sumRow, $remBoxCol).Text, $ws.Cells.Item($sumRow, $remKgCol).Text, ($sumRow - 4), $removed

    $drop = '상품코드', '번호', '입고단가', '입고금액', '잔량금액', '소비기한', '잔여일수', '지점명'
    foreach ($d in $drop + '입고일자', '구분') { if (-not $hdr.ContainsKey($d)) { throw "열 '$d'을(를) 찾지 못함" } }

    # 비교용 자료: 키(상품코드|입고일자|번호|구분) + 남길 열 값
    $ncol = $u.Column + $u.Columns.Count - 1
    $keepCols = @(); $boxSeen = 0
    for ($c = 1; $c -le $ncol; $c++) {
        $h = & $norm $ws.Cells.Item(3, $c).Text
        if ($h -eq '' -or $drop -contains $h) { continue }
        $prop = $h
        if ($h -eq 'Box') { $boxSeen++; $prop = if ($boxSeen -eq 1) { '입고Box' } else { '잔량Box' } }
        $keepCols += [pscustomobject]@{ Col = $c; Prop = $prop; Header = $ws.Cells.Item(3, $c).Text }
    }
    $records = New-Object System.Collections.Generic.List[object]
    $nr = $sumRow - 4
    if ($nr -ge 1) {
        $vals = $ws.Range($ws.Cells.Item(4, 1), $ws.Cells.Item($sumRow - 1, $ncol)).Value2
        if ($nr -eq 1) { $one = New-Object 'object[,]' 2, ($ncol + 1); for ($c = 1; $c -le $ncol; $c++) { $one[1, $c] = $ws.Cells.Item(4, $c).Value2 }; $vals = $one }
        $codeCol = $hdr['상품코드']; $dateCol = $hdr['입고일자']; $noCol = $hdr['번호']; $kindCol = $hdr['구분']
        $priceCol = $hdr['입고단가']
        $lastCode = ''; $seenKeys = @{}
        for ($i = 1; $i -le $nr; $i++) {
            $code = [string]$vals[$i, $codeCol]
            if ($code.Trim() -eq '') { $code = $lastCode } else { $lastCode = $code }
            $k = '{0}|{1}|{2}|{3}' -f $code, $vals[$i, $dateCol], $vals[$i, $noCol], $vals[$i, $kindCol]
            if ($seenKeys.ContainsKey($k)) { $seenKeys[$k]++; $k = "$k#$($seenKeys[$k])" } else { $seenKeys[$k] = 1 }
            $o = [ordered]@{ Key = $k }
            foreach ($kc in $keepCols) { $v = $vals[$i, $kc.Col]; $o[$kc.Prop] = if ($null -eq $v) { '' } else { ([string]$v).Trim() } }
            # 사이트 전용 열 (엑셀 파일에는 넣지 않음): 상품코드(알림 대상 구분용), 입고단가
            $o['상품코드'] = $code.Trim()
            $pv = $vals[$i, $priceCol]; $o['입고단가'] = if ($null -eq $pv) { '' } else { ([string]$pv).Trim() }
            $records.Add([pscustomobject]$o)
        }
    }

    # 2) 열 삭제 (오른쪽부터)
    $cols = foreach ($d in $drop) { $hdr[$d] }
    foreach ($c in ($cols | Sort-Object -Descending)) { [void]$ws.Columns.Item($c).Delete() }

    # 3) 1~2행 삭제
    [void]$ws.Range('A1:A2').EntireRow.Delete()
    @{ Sum = $sumText; Records = $records; Columns = $keepCols }
}

function Save-Snapshot($records) {
    $tmp = "$SnapFile.tmp"
    $records | Export-Csv -Path $tmp -NoTypeInformation -Encoding UTF8
    Move-Item -Path $tmp -Destination $SnapFile -Force
}

function Get-BGR([int]$r, [int]$g, [int]$b) { $r + 256 * $g + 65536 * $b }

# 두 자료(키 기준) 비교 → 신규/수정/삭제 목록
function Compare-Records($prevList, $records, $columns) {
    $prev = @{}; foreach ($p in $prevList) { $prev[[string]$p.Key] = $p }
    $cur  = @{}; foreach ($r in $records) { $cur[[string]$r.Key] = $r }
    $props = @($columns | ForEach-Object { $_.Prop })
    $prevProps = if (@($prevList).Count -gt 0) { @(@($prevList)[0].PSObject.Properties.Name) } else { $props }
    $cmpProps = @($props | Where-Object { $prevProps -contains $_ })
    $changes = New-Object System.Collections.Generic.List[object]
    foreach ($r in $records) {
        if (-not $prev.ContainsKey([string]$r.Key)) { $changes.Add([pscustomobject]@{ Kind = '신규'; Note = ''; Row = $r }); continue }
        $p = $prev[[string]$r.Key]; $diffs = @()
        foreach ($pr in $cmpProps) { if ([string]$p.$pr -ne [string]$r.$pr) { $diffs += ('{0}: {1} → {2}' -f $pr, $p.$pr, $r.$pr) } }
        if ($diffs.Count) { $changes.Add([pscustomobject]@{ Kind = '수정'; Note = ($diffs -join ', '); Row = $r }) }
    }
    foreach ($p in $prevList) { if (-not $cur.ContainsKey([string]$p.Key)) { $changes.Add([pscustomobject]@{ Kind = '삭제'; Note = ''; Row = $p }) } }
    , $changes
}

function ConvertTo-Num([string]$s) {
    $d = 0.0
    if ([double]::TryParse($s, [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$d)) { $d } else { 0.0 }
}

# 웹 사이트용 data.json 갱신 (직전 data.json과 비교해 오늘 변경 이력 누적)
function Save-WebData($fmt) {
    $null = New-Item -ItemType Directory -Force $WebDir
    $now = Get-Date
    $today = $now.ToString('yyyy-MM-dd')
    $props = @($fmt.Columns | ForEach-Object { $_.Prop })

    $prevData = $null
    if (Test-Path $WebData) { try { $prevData = Get-Content $WebData -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $prevData = $null } }

    $events = New-Object System.Collections.Generic.List[object]
    $prevChangedAt = @{}
    $changes = @()
    if ($prevData -and $prevData.rows) {
        if ($prevData.date -eq $today -and $prevData.events) { foreach ($e in $prevData.events) { $events.Add($e) } }
        foreach ($r in $prevData.rows) { if ($r.changedAt) { $prevChangedAt[[string]$r.Key] = @($r.changedAt, $r.changeKind) } }
        $changes = Compare-Records @($prevData.rows) $fmt.Records $fmt.Columns
    }
    $stampText = $now.ToString('yyyy-MM-dd HH:mm:ss')
    $changedNow = @{}
    foreach ($ch in $changes) {
        $changedNow[[string]$ch.Row.Key] = $ch.Kind
        $events.Add([pscustomobject][ordered]@{
            time = $stampText; kind = $ch.Kind; name = [string]$ch.Row.'상품명'; inDate = [string]$ch.Row.'입고일자'
            supplier = [string]$ch.Row.'입고처명'; box = [string]$ch.Row.'잔량Box'; kg = [string]$ch.Row.'잔량(Kg)'; note = $ch.Note
        })
    }
    while ($events.Count -gt 500) { $events.RemoveAt(0) }

    $rows = foreach ($r in $fmt.Records) {
        $o = [ordered]@{ Key = [string]$r.Key }
        foreach ($p in $props + '상품코드', '입고단가') { $o[$p] = [string]$r.$p }
        if ($changedNow.ContainsKey($o.Key)) { $o.changedAt = $stampText; $o.changeKind = $changedNow[$o.Key] }
        elseif ($prevChangedAt.ContainsKey($o.Key)) { $o.changedAt = $prevChangedAt[$o.Key][0]; $o.changeKind = $prevChangedAt[$o.Key][1] }
        else { $o.changedAt = ''; $o.changeKind = '' }
        [pscustomobject]$o
    }
    $box = 0.0; $kg = 0.0
    foreach ($r in $fmt.Records) { $box += ConvertTo-Num $r.'잔량Box'; $kg += ConvertTo-Num $r.'잔량(Kg)' }

    $colList = New-Object System.Collections.Generic.List[object]
    foreach ($c in $fmt.Columns) { $colList.Add((New-Object psobject -Property @{ prop = [string]$c.Prop; header = ([string]$c.Header -replace '\s+', ' ').Trim() })) }
    $nNew = @($changes | Where-Object Kind -eq '신규').Count
    $nMod = @($changes | Where-Object Kind -eq '수정').Count
    $nDel = @($changes | Where-Object Kind -eq '삭제').Count
    $rowArr = [object[]]@($rows)
    $totals = New-Object psobject -Property @{ box = [double]$box; kg = [double]([Math]::Round([double]$kg, 2)); rows = [int]$rowArr.Count }
    $lastCh = New-Object psobject -Property @{ new = [int]$nNew; mod = [int]$nMod; del = [int]$nDel; first = [bool](-not $prevData) }
    $data = New-Object System.Collections.Specialized.OrderedDictionary
    $data.Add('updated', $stampText); $data.Add('date', $today); $data.Add('branch', $Branch)
    $data.Add('totals', $totals); $data.Add('lastChanges', $lastCh)
    $data.Add('columns', $colList.ToArray()); $data.Add('rows', $rowArr); $data.Add('events', $events.ToArray())
    $json = $data | ConvertTo-Json -Depth 6 -Compress
    $tmp = "$WebData.tmp"
    [IO.File]::WriteAllText($tmp, $json, (New-Object Text.UTF8Encoding $false))
    Move-Item -Path $tmp -Destination $WebData -Force
    'data.json 갱신: Box {0:N0} / Kg {1:N2} / {2}줄 / 변경 신규 {3}·수정 {4}·삭제 {5}' -f [double]$box, [double]$kg, $rowArr.Count, $nNew, $nMod, $nDel
}

# 직전 실행 자료와 비교해 신규/수정/삭제 줄만 따로 저장
function Save-Changes($xl, $fmt, [string]$stamp) {
    if (-not (Test-Path $SnapFile)) {
        Save-Snapshot $fmt.Records
        Write-Log '직전 자료가 없어 이번 자료를 비교 기준으로 저장 (변경분 파일 없음)'
        return
    }
    $prevList = @(Import-Csv -Path $SnapFile -Encoding UTF8)
    $changes = Compare-Records $prevList $fmt.Records $fmt.Columns

    $nNew = @($changes | Where-Object Kind -eq '신규').Count
    $nMod = @($changes | Where-Object Kind -eq '수정').Count
    $nDel = @($changes | Where-Object Kind -eq '삭제').Count

    if ($changes.Count -eq 0) {
        Write-Log '직전 자료와 비교: 변경 없음 (변경분 파일 만들지 않음)'
        Save-Snapshot $fmt.Records
        return
    }

    $order = @{ '신규' = 0; '수정' = 1; '삭제' = 2 }
    $sorted = @($changes | Sort-Object @{ e = { $order[$_.Kind] } }, @{ e = { $_.Row.'상품명' } }, @{ e = { $_.Row.'입고일자' } })
    $headers = @('변경구분', '변경내용') + @($fmt.Columns | ForEach-Object { $_.Header })
    $nC = $headers.Count; $nR = $sorted.Count + 1
    $numFmt = @{ '입고Box' = '#,##0'; '잔량Box' = '#,##0'; '입고(Kg)' = '#,##0.00'; '잔량(Kg)' = '#,##0.00' }
    $arr = New-Object 'object[,]' $nR, $nC
    for ($c = 0; $c -lt $nC; $c++) { $arr[0, $c] = $headers[$c] }
    for ($i = 1; $i -lt $nR; $i++) {
        $ch = $sorted[$i - 1]
        $arr[$i, 0] = $ch.Kind; $arr[$i, 1] = $ch.Note
        $c = 2
        foreach ($col in $fmt.Columns) {
            $v = [string]$ch.Row.($col.Prop); $d = 0.0
            if ($numFmt.ContainsKey($col.Prop) -and [double]::TryParse($v, [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$d)) { $arr[$i, $c] = $d } else { $arr[$i, $c] = $v }
            $c++
        }
    }

    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = '변경분'
    # 숫자 열 외에는 텍스트 서식(입고일자 등이 날짜로 바뀌지 않게)
    $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($nR, $nC)).NumberFormat = '@'
    $c = 3
    foreach ($col in $fmt.Columns) {
        if ($numFmt.ContainsKey($col.Prop)) { $ws.Range($ws.Cells.Item(2, $c), $ws.Cells.Item([Math]::Max(2, $nR), $c)).NumberFormat = $numFmt[$col.Prop] }
        $c++
    }
    $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($nR, $nC)).Value2 = $arr
    $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item(1, $nC)).Font.Bold = $true
    $color = @{ '신규' = (Get-BGR 198 239 206); '수정' = (Get-BGR 255 235 156); '삭제' = (Get-BGR 255 199 206) }
    for ($i = 1; $i -lt $nR; $i++) { $ws.Range($ws.Cells.Item($i + 1, 1), $ws.Cells.Item($i + 1, $nC)).Interior.Color = $color[$sorted[$i - 1].Kind] }
    [void]$ws.Columns.AutoFit()
    if ($ws.Columns.Item(2).ColumnWidth -gt 60) { $ws.Columns.Item(2).ColumnWidth = 60 }

    $path = Join-Path $SaveDir ($stamp + '_마장재고_변경.xlsx')
    $xl.DisplayAlerts = $false
    $wb.SaveAs($path, 51)
    $xl.DisplayAlerts = $true
    $wb.Close($false)
    Write-Log "변경분 저장: $path  (신규 $nNew / 수정 $nMod / 삭제 $nDel)"
    Save-Snapshot $fmt.Records
}

try {
    Write-Log "=== 시작 ($Mode) ==="

    # 1) 프로그램 실행 / 로그인
    $proc = Get-Process -Name SMVATPDA3 -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $proc) {
        Write-Log '프로그램 실행'
        $proc = Start-Process -FilePath $ExePath -WorkingDirectory (Split-Path $ExePath) -PassThru
    }
    $procId = [uint32]$proc.Id

    $state = Wait-Until {
        # 최소화되어 있으면 메인 창이 '안 보임'으로 잡히므로 먼저 복원
        foreach ($a in ([WinCtl]::Tops($procId) | Where-Object { $_.Cls -eq 'TApplication' })) {
            if ([WinCtl]::IsIconic($a.H)) { [WinCtl]::Restore($a.H); Start-Sleep -Milliseconds 500 }
        }
        $login = Get-Top $procId 'TSM000001Frm'
        $main  = Get-Top $procId 'TSM000002Frm'
        if ($login -and $login.Vis) { 'login' }
        elseif ($main -and $main.Vis -and $main.Text -like '*사용자ID*') { 'main' }
    } 90 '로그인 창 또는 메인 창'

    if ($state -eq 'login') {
        Start-Sleep -Seconds 1
        $login = Get-Top $procId 'TSM000001Frm'
        $kids  = [WinCtl]::Kids($login.H)
        $edits = $kids | Where-Object { $_.Cls -eq 'TEdit' -and $_.Vis } | Sort-Object T
        if ($edits.Count -lt 2) { throw '로그인 입력칸을 찾지 못함' }
        [WinCtl]::SetText($edits[0].H, $UserId)
        [WinCtl]::SetText($edits[1].H, $Password)
        $ok = $kids | Where-Object { $_.Text -like '확인*' } | Select-Object -First 1
        [WinCtl]::Click($ok.H)
        Wait-Until {
            $l = Get-Top $procId 'TSM000001Frm'
            $m = Get-Top $procId 'TSM000002Frm'
            ($m -and $m.Vis -and $m.Text -like '*사용자ID*' -and -not ($l -and $l.Vis))
        } 90 '로그인 완료' | Out-Null
        Write-Log "로그인 완료 (ID $UserId)"
        Start-Sleep -Seconds 2
    } else {
        Write-Log '이미 로그인되어 있음'
    }

    $main = Get-Top $procId 'TSM000002Frm'
    $mdi  = [WinCtl]::Kids($main.H) | Where-Object { $_.Cls -eq 'MDIClient' } | Select-Object -First 1

    # 2) 선택출고 재고집계 화면 열기
    $form = [WinCtl]::Kids($mdi.H) | Where-Object { $_.Cls -eq 'TSM220902Frm' } | Select-Object -First 1
    if (-not $form) {
        $btn = [WinCtl]::Kids($mdi.H) | Where-Object { $_.Cls -eq 'TButton' -and $_.Text -eq '선택출고 재고 집계' } | Select-Object -First 1
        if (-not $btn) {
            $tb = [WinCtl]::Kids($main.H) | Where-Object { $_.Cls -eq 'TToolBar' } | Select-Object -First 1
            [WinCtl]::ClickAt($tb.H, 84, 22)   # 툴바의 '매입매출' 버튼
            $btn = Wait-Until { [WinCtl]::Kids($mdi.H) | Where-Object { $_.Cls -eq 'TButton' -and $_.Text -eq '선택출고 재고 집계' } | Select-Object -First 1 } 30 '매입매출 화면'
            Write-Log '매입매출 화면 열림'
        }
        [WinCtl]::Click($btn.H)
        $form = Wait-Until { [WinCtl]::Kids($mdi.H) | Where-Object { $_.Cls -eq 'TSM220902Frm' } | Select-Object -First 1 } 30 '선택출고 재고집계 화면'
        Start-Sleep -Seconds 2
    }
    Write-Log '선택출고 재고집계 화면 열림'
    $form = [WinCtl]::Kids($mdi.H) | Where-Object { $_.Cls -eq 'TSM220902Frm' } | Select-Object -First 1
    $fk = [WinCtl]::Kids($form.H)

    function Find-Rel($cls, $dx, $dy) {
        $fk | Where-Object { $_.Cls -eq $cls -and [Math]::Abs(($_.L - $form.L) - $dx) -le 8 -and [Math]::Abs(($_.T - $form.T) - $dy) -le 8 } | Select-Object -First 1
    }

    # 3) 기준일자 = 오늘, 본지점번호 = 01 (엔터)
    $today = Get-Date -Format 'yyyy-MM-dd'
    $dateEdit = $fk | Where-Object { $_.Cls -eq 'TDateEdit' } | Select-Object -First 1
    if ($dateEdit) {
        if ([WinCtl]::GetText($dateEdit.H) -ne $today) { [WinCtl]::SetText($dateEdit.H, $today) }
        $d = [WinCtl]::GetText($dateEdit.H)
        if ($d -ne $today) { throw "기준일자 설정 실패 ($d)" }
    }
    $brFrom = Find-Rel 'TEdit' 102 93
    if (-not $brFrom) { throw '본지점번호 입력칸을 찾지 못함' }
    [WinCtl]::SetText($brFrom.H, $Branch)
    [WinCtl]::PressEnter($brFrom.H)
    Start-Sleep -Seconds 1
    $brName = Find-Rel 'TEdit' 165 93
    $brNameText = if ($brName) { [WinCtl]::GetText($brName.H) } else { '' }
    Write-Log "기준일자 $today, 본지점 $Branch ($brNameText)"

    # 4) 조회
    $q = $fk | Where-Object { $_.Text -eq '조회(F7)' } | Select-Object -First 1
    [WinCtl]::Click($q.H)
    $amtBox = $fk | Where-Object { $_.Cls -eq 'TNumberEdit' -and ($_.T - $form.T) -gt 400 } | Sort-Object L | Select-Object -Last 1
    Start-Sleep -Seconds 5
    $prev = ''; $stable = 0
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($sw.Elapsed.TotalSeconds -lt 180) {
        $cur = [WinCtl]::GetText($amtBox.H)
        if ($cur -ne '' -and $cur -ne '0' -and $cur -eq $prev) { $stable++ } else { $stable = 0 }
        if ($stable -ge 3) { break }
        $prev = $cur
        Start-Sleep -Seconds 1
    }
    Write-Log "조회 완료 (화면 잔량금액 $prev)"

    # 5) 엑셀보내기
    $before = @{}
    foreach ($wb in (Get-ExportBooks)) { $before[$wb.Name] = $true }
    $xbtn = $fk | Where-Object { $_.Text -eq '엑셀보내기' } | Select-Object -First 1
    [WinCtl]::Click($xbtn.H)
    Write-Log '엑셀보내기 클릭'

    $book = Wait-Until {
        foreach ($wb in (Get-ExportBooks)) {
            if ($before.ContainsKey($wb.Name)) { continue }
            try {
                if (-not $wb.Application.Ready) { continue }
                $ws = $wb.Worksheets.Item(1)
                $u = $ws.UsedRange
                $last = $u.Row + $u.Rows.Count - 1
                for ($r = $last; $r -ge [Math]::Max(1, $last - 5); $r--) {
                    if ($ws.Cells.Item($r, 2).Text -like '*합*계*') { return $wb }
                }
            } catch {}
        }
    } 300 '엑셀 내보내기 완료'
    Start-Sleep -Seconds 2

    # 6) 저장
    $ws = $book.Worksheets.Item(1)
    $u = $ws.UsedRange
    $last = $u.Row + $u.Rows.Count - 1
    $sumRow = $null
    for ($r = $last; $r -ge 1; $r--) { if ($ws.Cells.Item($r, 2).Text -like '*합*계*') { $sumRow = $r; break } }
    if (-not $sumRow) { throw '엑셀에서 합계 줄을 찾지 못함' }

    # 상품명이 빈 줄(같은 상품의 이어지는 줄)에 위 줄의 상품명/원산지/등급(B~D열) 채우기
    if ($sumRow -gt 5) {
        $filled = Fill-ProductColumns $ws 4 ($sumRow - 1)
        Write-Log "상품명/원산지/등급 빈칸 채움: $filled 줄"
    }

    # '관리 입금' 줄 삭제, 필요 없는 열 삭제, 1~2행(제목) 삭제
    $fmt = Format-StockSheet $ws
    $sumText = $fmt.Sum

    $xl = $book.Application
    if ($Mode -eq 'Web') {
        # 웹 모드: 엑셀 파일은 저장하지 않고 사이트용 data.json만 갱신
        Write-Log (Save-WebData $fmt)
    } else {
        $stamp = Get-Date -Format 'yyyyMMdd_HHmm'
        if (Test-Path (Join-Path $SaveDir ($stamp + '_마장재고.xlsx'))) { $stamp = Get-Date -Format 'yyyyMMdd_HHmmss' }
        $path = Join-Path $SaveDir ($stamp + '_마장재고.xlsx')
        $xl.DisplayAlerts = $false
        $book.SaveAs($path, 51)
        $xl.DisplayAlerts = $true
        Write-Log "저장: $path  ($sumText)"

        # 직전 실행과 비교해 변경분만 따로 저장
        Save-Changes $xl $fmt $stamp
    }

    # 7) 정리: 엑셀 통합문서 닫기 (그 엑셀에 다른 문서가 없으면 엑셀 종료)
    #    매일 모드는 화면도 닫음. 웹 모드는 매분 다시 쓰므로 화면을 열어 둠
    $xl.DisplayAlerts = $false
    $book.Close($false)
    if ($xl.Workbooks.Count -eq 0) { $xl.Quit() }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    if ($Mode -ne 'Web') { [WinCtl]::Close($form.H) }

    Write-Log '=== 완료 ==='
    exit 0
}
catch {
    Write-Log "오류: $($_.Exception.Message) [줄 $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim())]"
    exit 1
}
