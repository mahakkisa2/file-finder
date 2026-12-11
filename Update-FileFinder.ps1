<#
.SYNOPSIS
    🔎 Update-FileFinder — 원래 파일은 그대로 두고, 바탕화면 "파일 찾기" 폴더에
    유형별 바로가기를 만들어 줍니다.

.DESCRIPTION
    - 원래 파일은 절대 옮기거나 지우지 않습니다. 바로가기(.lnk)만 만듭니다.
    - 이미지\JPG, 문서\PDF 처럼 유형 → 형식 폴더로 나눕니다.
    - 한 폴더에 SplitAt(기본 300)개가 넘으면 연도별 폴더로 한 번 더 나눕니다.
    - 다시 실행하면: 새 파일은 추가, 사라진 파일의 바로가기는 삭제,
      옮겨진 파일은 새 위치로 바로가기를 다시 만듭니다.
    - 스크립트가 지우는 것은 자기가 만든 바로가기뿐입니다.
    - 기본은 미리보기! 실제로 만들려면 -Apply 를 붙이세요.
    - -Install 로 Windows 작업 스케줄러에 등록하면 매주 월요일 09:00 에
      자동으로 다시 검사합니다 (컴퓨터가 꺼져 있었으면 다음에 켤 때 실행).

.EXAMPLE
    .\Update-FileFinder.ps1            # 미리보기 (아무것도 만들지 않음)
    .\Update-FileFinder.ps1 -Apply     # 바로가기 만들기/갱신
    .\Update-FileFinder.ps1 -Install   # 매주 월요일 자동 검사 등록
    .\Update-FileFinder.ps1 -Uninstall # 자동 검사 끄기
#>
[CmdletBinding()]
param(
    [string]$Root = (Join-Path ([Environment]::GetFolderPath('Desktop')) '파일 찾기'),
    [string[]]$ScanRoot = @($env:USERPROFILE),
    [switch]$Apply,
    [int]$SplitAt = 300,
    [switch]$Install,     # 매주 자동 검사 등록
    [switch]$Uninstall,   # 매주 자동 검사 해제
    [ValidateSet('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday')]
    [string]$Day = 'Monday',
    [string]$At = '09:00',
    [string]$TaskName = '파일 찾기 폴더 갱신 (매주 월요일)'
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$started = Get-Date

# ───────────────────────── 분류표 ─────────────────────────
$Map = @{}
function Set-Cat([string]$exts, [string]$top, [string]$sub) {
    foreach ($e in $exts -split ' ') { $Map[".$e"] = @($top, $sub) }
}
Set-Cat 'jpg jpeg jfif'                 '이미지' 'JPG'
Set-Cat 'png'                           '이미지' 'PNG'
Set-Cat 'gif'                           '이미지' 'GIF'
Set-Cat 'heic heif'                     '이미지' 'HEIC'
Set-Cat 'bmp webp tif tiff raw cr2 nef arw dng psd' '이미지' '기타 이미지'
Set-Cat 'mp4'                           '동영상' 'MP4'
Set-Cat 'mov'                           '동영상' 'MOV'
Set-Cat 'mkv'                           '동영상' 'MKV'
Set-Cat 'avi wmv webm flv m4v 3gp'      '동영상' '기타 동영상'
Set-Cat 'pdf'                           '문서' 'PDF'
Set-Cat 'hwp hwpx'                      '문서' '한글(HWP)'
Set-Cat 'doc docx'                      '문서' '워드(DOCX)'
Set-Cat 'txt'                           '문서' '텍스트(TXT)'
Set-Cat 'rtf odt'                       '문서' '기타 문서'
Set-Cat 'xls xlsx xlsm'                 '스프레드시트' '엑셀'
Set-Cat 'csv'                           '스프레드시트' 'CSV'
Set-Cat 'ppt pptx'                      '프레젠테이션' '파워포인트'
Set-Cat 'mp3'                           '음악' 'MP3'
Set-Cat 'wav flac aac ogg m4a wma'      '음악' '기타 음악'
Set-Cat 'zip'                           '압축파일' 'ZIP'
Set-Cat '7z rar alz egg tar gz tgz'     '압축파일' '기타 압축'
Set-Cat 'msi exe'                       '설치파일' ''

# 들어가지 않을 폴더 이름 (개발용·시스템)
$SkipDirs = @('node_modules', 'venv', 'env', '__pycache__', 'site-packages', 'AppData',
              'bin', 'obj', '$RECYCLE.BIN', 'System Volume Information')
# 프로그램에 딸려 오는 안내문 txt 는 빼기
$NoiseTxt = '^(license|licence|readme|changelog|changes|notice|copying|authors|third[-_ ]?party|credits|version)'

$IndexPath  = Join-Path $Root '.index.json'
$ReportPath = Join-Path $Root '_마지막 검사 결과.txt'
$rootFull   = [IO.Path]::GetFullPath($Root).TrimEnd('\')
$HiddenSys  = [IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System

function Write-Tag($tag, $color, $msg) {
    Write-Host ('[{0}] ' -f $tag) -ForegroundColor $color -NoNewline; Write-Host $msg
}
function Format-Pad([string]$s, [int]$w) {   # 한글은 두 칸으로 계산해서 정렬
    $len = 0; foreach ($ch in $s.ToCharArray()) { $len += if ([int]$ch -ge 0x1100) { 2 } else { 1 } }
    $s + (' ' * [Math]::Max(1, $w - $len))
}

# ───────────────────────── 매주 자동 검사 등록 / 해제 ─────────────────────────
if ($Uninstall) {
    if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
        Write-Tag '완료' Green "자동 검사를 껐어요: $TaskName"
    } else {
        Write-Tag '안내' Yellow "등록된 자동 검사가 없어요: $TaskName"
    }
    exit 0
}
if ($Install) {
    # 이 스크립트 파일 자신을 매주 -Apply 로 실행하도록 작업 스케줄러에 등록
    $argLine = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$PSCommandPath`" -Apply"
    if ($PSBoundParameters.ContainsKey('Root')) { $argLine += " -Root `"$Root`"" }
    $action   = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $argLine
    $trigger  = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $Day -At $At
    $settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries `
                    -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 30)
    Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings `
        -Description '바탕화면 파일 찾기 폴더에 새 파일 바로가기를 추가하고 사라진 파일은 뺍니다. 원래 파일은 옮기지 않습니다.' `
        -Force | Out-Null
    $next = (Get-ScheduledTaskInfo -TaskName $TaskName).NextRunTime.ToString('yyyy-MM-dd HH:mm')
    $dayKo = @{ Monday = '월요일'; Tuesday = '화요일'; Wednesday = '수요일'; Thursday = '목요일'
                Friday = '금요일'; Saturday = '토요일'; Sunday = '일요일' }[$Day]
    Write-Tag '완료' Green "매주 $dayKo $At 에 자동 검사하도록 등록했어요. 다음 실행: $next"
    Write-Host '  끄려면: .\Update-FileFinder.ps1 -Uninstall' -ForegroundColor DarkGray
    exit 0
}

Write-Host ''
Write-Host '  🔎 파일 찾기 폴더 갱신' -ForegroundColor Cyan
Write-Host "  만들 곳: $Root" -ForegroundColor DarkGray
Write-Host "  검사할 곳: $($ScanRoot -join ', ')" -ForegroundColor DarkGray
Write-Host ''

# ───────────────────────── 1. 검사 ─────────────────────────
$found   = New-Object System.Collections.Generic.List[object]
$skipped = New-Object System.Collections.Generic.List[object]
$stack   = New-Object System.Collections.Generic.Stack[object]
foreach ($r in $ScanRoot) { if (Test-Path -LiteralPath $r) { $stack.Push(@((New-Object IO.DirectoryInfo $r), 0)) } }

while ($stack.Count -gt 0) {
    $dir, $depth = $stack.Pop()
    if ($depth -gt 40) { continue }
    if ($dir.FullName.TrimEnd('\') -eq $rootFull) { continue }   # 파일 찾기 폴더 자신
    try { $subs = $dir.GetDirectories(); $files = $dir.GetFiles() } catch { continue }

    $subNames = @{}; foreach ($s in $subs) { $subNames[$s.Name.ToLower()] = $true }
    if ($subNames['assets'] -and $subNames['projectsettings']) {
        $skipped.Add([pscustomobject]@{ Kind = 'Unity 프로젝트'; Path = $dir.FullName }); continue
    }
    # 프로그램 폴더: DLL 이 많거나, 실행파일+DLL 이 같이 있거나, 제거 프로그램이 있으면
    $dllCount = 0; $exeCount = 0; $hasUninstall = $false
    foreach ($f in $files) {
        if ($f.Extension -ieq '.dll') { $dllCount++ }
        elseif ($f.Extension -ieq '.exe') { $exeCount++; if ($f.Name -match '^unins') { $hasUninstall = $true } }
    }
    if ($dllCount -ge 5 -or ($exeCount -ge 1 -and $dllCount -ge 1) -or $hasUninstall) {
        $skipped.Add([pscustomobject]@{ Kind = '프로그램 폴더'; Path = $dir.FullName }); continue
    }

    foreach ($f in $files) {
        if ($f.Attributes -band $HiddenSys) { continue }
        $c = $Map[$f.Extension.ToLower()]
        if (-not $c) { continue }
        if ($f.Extension -ieq '.exe' -and $dllCount -gt 0) { continue }          # 프로그램 본체
        if ($f.Extension -ieq '.txt' -and $f.BaseName -match $NoiseTxt) { continue }
        $found.Add([pscustomobject]@{ File = $f; Top = $c[0]; Sub = $c[1]; Folder = $null; Keep = $false })
    }
    foreach ($s in $subs) {
        if ($s.Attributes -band $HiddenSys) { continue }
        if ($s.Name.StartsWith('.') -or ($SkipDirs -contains $s.Name)) { continue }
        $stack.Push(@($s, ($depth + 1)))
    }
}

# ───────────────────────── 2. 넣을 폴더 정하기 ─────────────────────────
foreach ($g in ($found | Group-Object { "$($_.Top)|$($_.Sub)" })) {
    $split = $g.Count -gt $SplitAt
    foreach ($it in $g.Group) {
        $folder = Join-Path $Root $it.Top
        if ($it.Sub) { $folder = Join-Path $folder $it.Sub }
        if ($split)  { $folder = Join-Path $folder ($it.File.LastWriteTime.Year.ToString()) }
        $it.Folder = $folder
    }
}

# 지난번 기록 (원래 파일 경로 → 바로가기 경로)
$record = @{}
if (Test-Path -LiteralPath $IndexPath) {
    $j = Get-Content -LiteralPath $IndexPath -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($p in $j.PSObject.Properties) { $record[$p.Name] = $p.Value }
}
$owned = @{}; foreach ($v in $record.Values) { $owned[$v.ToLower()] = $true }

$desired = @{}   # 원래 파일 → 바로가기
$taken   = @{}
# 2-1. 위치가 그대로인 건 지난번 이름 그대로 유지
foreach ($it in $found) {
    $t = $it.File.FullName; $old = $record[$t]
    if ($old -and ((Split-Path $old -Parent) -eq $it.Folder) -and (Test-Path -LiteralPath $old)) {
        $desired[$t] = $old; $taken[$old.ToLower()] = $true; $it.Keep = $true
    }
}
# 2-2. 새로 생긴 것에 이름 붙이기 (겹치면 원래 폴더 이름 붙이기)
function Test-Taken([string]$p) {
    $k = $p.ToLower()
    $taken.ContainsKey($k) -or ((Test-Path -LiteralPath $p) -and -not $owned.ContainsKey($k))
}
foreach ($it in ($found | Where-Object { -not $_.Keep } | Sort-Object { $_.File.FullName })) {
    $f = $it.File
    $cand = Join-Path $it.Folder ($f.Name + '.lnk')
    if (Test-Taken $cand) {
        $base = '{0} ({1})' -f $f.BaseName, $f.Directory.Name
        $cand = Join-Path $it.Folder ($base + $f.Extension + '.lnk'); $n = 2
        while (Test-Taken $cand) { $cand = Join-Path $it.Folder ('{0} {1}{2}.lnk' -f $base, $n, $f.Extension); $n++ }
    }
    $desired[$f.FullName] = $cand; $taken[$cand.ToLower()] = $true
}

$toRemove = @($record.Keys | Where-Object { $desired[$_] -ne $record[$_] })
$toCreate = @($found | Where-Object { -not $_.Keep })

# ───────────────────────── 3. 요약 ─────────────────────────
Write-Host '  유형 / 형식' -ForegroundColor DarkGray
foreach ($g in ($found | Group-Object Top | Sort-Object Count -Descending)) {
    Write-Host ('  ' + (Format-Pad $g.Name 16)) -ForegroundColor Cyan -NoNewline
    Write-Host ('{0,7:N0}개' -f $g.Count)
    foreach ($s in ($g.Group | Group-Object Sub | Sort-Object Count -Descending)) {
        if (-not $s.Name) { continue }
        $note = if ($s.Count -gt $SplitAt) { '  (연도별로 나눔)' } else { '' }
        Write-Host ('    └ ' + (Format-Pad $s.Name 14)) -NoNewline
        Write-Host ('{0,6:N0}개' -f $s.Count) -NoNewline
        Write-Host $note -ForegroundColor DarkGray
    }
}
Write-Host ''
Write-Host '  파일이 가장 많이 나온 원래 폴더 (이상한 게 섞였는지 확인용)' -ForegroundColor DarkGray
$found | Group-Object { $_.File.DirectoryName } | Sort-Object Count -Descending | Select-Object -First 12 | ForEach-Object {
    Write-Host ('  {0,6:N0}개  {1}' -f $_.Count, $_.Name.Replace($env:USERPROFILE, '~'))
}
Write-Host ''
Write-Host ('  건너뛴 폴더: Unity 프로젝트 {0}개, 프로그램 폴더 {1}개' -f `
    @($skipped | Where-Object Kind -eq 'Unity 프로젝트').Count, @($skipped | Where-Object Kind -eq '프로그램 폴더').Count) -ForegroundColor DarkGray
$skipped | Where-Object Kind -eq 'Unity 프로젝트' | Select-Object -First 8 | ForEach-Object {
    Write-Host ('    - {0}' -f $_.Path.Replace($env:USERPROFILE, '~')) -ForegroundColor DarkGray
}
Write-Host ''
$summary = '찾은 파일 {0:N0}개 · 새로 만들 바로가기 {1:N0}개 · 지울 바로가기 {2:N0}개 · 그대로 {3:N0}개  ({4:N0}초)' -f `
    $found.Count, $toCreate.Count, $toRemove.Count, ($found.Count - $toCreate.Count), ((Get-Date) - $started).TotalSeconds

if (-not $Apply) {
    Write-Tag '미리보기' Yellow $summary
    Write-Host '  아무것도 만들지 않았어요. 실제로 하려면 -Apply 를 붙이세요.' -ForegroundColor DarkGray
    exit 0
}

# ───────────────────────── 4. 실행 ─────────────────────────
if (-not (Test-Path -LiteralPath $Root)) { New-Item -ItemType Directory -Path $Root | Out-Null }

# 4-1. 사라졌거나 옮겨진 파일의 바로가기 지우기 (내가 만든 .lnk 만)
$removed = 0
foreach ($t in $toRemove) {
    $lnk = $record[$t]
    if ($lnk -like "$rootFull\*.lnk" -and (Test-Path -LiteralPath $lnk)) {
        Remove-Item -LiteralPath $lnk -Force; $removed++
    }
}

# 4-2. 새 바로가기 만들기
#  WScript.Shell 은 풀어쓴 한글(ㅎㅏㄴ 같은 자모)을 다른 글자로 바꿔 버려서,
#  유니코드를 그대로 다루는 IShellLinkW 를 직접 씁니다.
if (-not ('FileFinder.Lnk' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
namespace FileFinder {
    [ComImport, Guid("00021401-0000-0000-C000-000000000046")] class CShellLink {}
    [ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("000214F9-0000-0000-C000-000000000046")]
    interface IShellLinkW {
        void GetPath([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder f, int cch, IntPtr pfd, int flags);
        void GetIDList(out IntPtr ppidl);
        void SetIDList(IntPtr pidl);
        void GetDescription([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int cch);
        void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string s);
        void GetWorkingDirectory([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int cch);
        void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string s);
        void GetArguments([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int cch);
        void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string s);
        void GetHotkey(out short k);
        void SetHotkey(short k);
        void GetShowCmd(out int c);
        void SetShowCmd(int c);
        void GetIconLocation([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int cch, out int i);
        void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string s, int i);
        void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string s, int r);
        void Resolve(IntPtr hwnd, int flags);
        void SetPath([MarshalAs(UnmanagedType.LPWStr)] string s);
    }
    public static class Lnk {
        public static void Create(string lnk, string target, string workDir) {
            var l = (IShellLinkW)new CShellLink();
            l.SetPath(target);
            l.SetWorkingDirectory(workDir);
            ((IPersistFile)l).Save(lnk, true);
            Marshal.ReleaseComObject(l);
        }
        public static string Target(string lnk) {
            var l = (IShellLinkW)new CShellLink();
            ((IPersistFile)l).Load(lnk, 0);
            var sb = new StringBuilder(32768);
            l.GetPath(sb, sb.Capacity, IntPtr.Zero, 0x4 /* SLGP_RAWPATH */);
            Marshal.ReleaseComObject(l);
            return sb.ToString();
        }
    }
}
'@
}
$made = 0; $failed = 0; $final = @{}
foreach ($k in $desired.Keys) { $final[$k] = $desired[$k] }
$i = 0
foreach ($it in $toCreate) {
    $i++
    if ($i % 50 -eq 0) { Write-Progress -Activity '바로가기 만드는 중' -Status "$i / $($toCreate.Count)" -PercentComplete ($i / $toCreate.Count * 100) }
    $t = $it.File.FullName; $lnk = $desired[$t]
    try {
        if (-not (Test-Path -LiteralPath $it.Folder)) { New-Item -ItemType Directory -Path $it.Folder -Force | Out-Null }
        [FileFinder.Lnk]::Create($lnk, $t, $it.File.DirectoryName)
        if ([FileFinder.Lnk]::Target($lnk) -cne $t) { throw '경로가 바뀌어 저장됨' }   # 만든 즉시 검증
        $made++
    } catch {
        $final.Remove($t); $failed++
        if (Test-Path -LiteralPath $lnk) { Remove-Item -LiteralPath $lnk -Force }
    }
}
Write-Progress -Activity '바로가기 만드는 중' -Completed

# 4-3. 비어 버린 폴더 정리 (파일 찾기 폴더 안에서만)
Get-ChildItem -LiteralPath $Root -Directory -Recurse -Force |
    Sort-Object { $_.FullName.Length } -Descending |
    Where-Object { -not (Get-ChildItem -LiteralPath $_.FullName -Force) } |
    ForEach-Object { Remove-Item -LiteralPath $_.FullName -Force }

# 4-4. 기록 저장
$final | ConvertTo-Json -Depth 2 | Set-Content -LiteralPath $IndexPath -Encoding UTF8 -Force
$li = Get-Item -LiteralPath $IndexPath -Force
$li.Attributes = $li.Attributes -bor [IO.FileAttributes]::Hidden

$result = '{0}  새로 만듦 {1:N0}개 · 지움 {2:N0}개 · 실패 {3:N0}개 · 전체 {4:N0}개' -f `
    (Get-Date).ToString('yyyy-MM-dd HH:mm'), $made, $removed, $failed, $final.Count
@(
    '파일 찾기 폴더 — 마지막 검사 결과'
    ''
    $result
    ''
    '이 폴더의 항목은 모두 바로가기예요. 원래 파일은 제자리에 그대로 있어요.'
    '원래 위치로 가려면: 바로가기 오른쪽 클릭 → "파일 위치 열기"'
    '매주 월요일에 자동으로 다시 검사해서 새 파일을 추가하고, 사라진 파일은 뺍니다.'
) | Set-Content -LiteralPath $ReportPath -Encoding UTF8

Write-Tag '완료' Green $result
