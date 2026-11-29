<# : batch
@echo off
setlocal
set "LOC_SCRIPT=%~f0"
set "LOC_ARG=%~1"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$t=[IO.File]::ReadAllText($env:LOC_SCRIPT,[Text.Encoding]::UTF8); Invoke-Expression $t"
echo.
pause
exit /b
#>

# ===== 모드 번역 도우미 =====

$ErrorActionPreference = 'Stop'
$US = [char]0x1F
$RS = [char]0x1E   # 겹치는 번역에서 다른 번역이 여럿일 때 구분
$GS = [char]0x1D   # 겹치는 번역의 출처 안에서 이름, 파일 대상 모드, 설치 여부 구분
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$ToolVersion = '1.7'
$MainName = 'korean-translation-supplement'
$MainTitle = '한글화 보충(Korean Translation Supplement)'
$PersonalName = 'korean-translation-supplement-personal'
$PersonalTitle = '한글화 보충 - 개인용 번역(Korean Translation Supplement - Personal)'
$BaseOverlay = @($MainName, $PersonalName)
$OverlayNames = $BaseOverlay   # 번역을 담는 작업 대상 모드 (마지막에 읽음). 직접 만든 번역 모드가 작업 대상이면 그 모드도 들어감
# 작업 대상 (Set-TargetMod가 정함): 한글화 보충, 개인용 번역, 또는 작업 중인 모드 폴더에 넣은 직접 만든 번역 모드
$SuppName = $MainName
$SuppTitle = $MainTitle
$IsPersonal = $false
$IsCustom = $false
$TargetLabel = '한글화 보충'

function Test-MainExists { return (Test-Path -LiteralPath (Join-Path (Get-WorkDir) $MainName) -PathType Container) }

# 작업 중인 모드 폴더의 번역 모드: info.json의 name이 폴더 이름과 같고 locale\ko 폴더가 있는 것
function Get-TargetCandidates {
    $out = New-Object System.Collections.Generic.List[object]
    $wd = Get-WorkDir
    if (-not (Test-Path -LiteralPath $wd)) { return ,$out }
    foreach ($d in (Get-ChildItem -LiteralPath $wd -Directory | Sort-Object Name)) {
        $ip = Join-Path $d.FullName 'info.json'
        if (-not (Test-Path -LiteralPath $ip) -or -not (Test-Path -LiteralPath (Join-Path $d.FullName 'locale\ko'))) { continue }
        $j = $null
        try { $j = (Read-TextUtf8 $ip) | ConvertFrom-Json } catch { continue }
        $nm = [string]$j.name
        if (-not $nm -or $nm -ne $d.Name) { continue }
        $t = ([string]$j.title).Trim(); if (-not $t) { $t = $nm }
        $out.Add([pscustomobject]@{ Name = $nm; Title = $t; Version = [string]$j.version })
    }
    return ,$out
}

# 작업 대상 정하기: 설정(메인 메뉴 5)에서 고른 것. 고른 적이 없거나 없어졌으면
# 한글화 보충이 있으면 한글화 보충, 직접 만든 번역 모드 하나만 있으면 그 모드, 그 외에는 개인용 번역
function Set-TargetMod([string]$ModsDir) {
    $want = ''
    try { $want = [string](Load-Settings)['작업대상'] } catch { }
    $cands = Get-TargetCandidates
    $custom = @($cands | Where-Object { $_.Name -ne $MainName -and $_.Name -ne $PersonalName })
    $hasPers = (@($cands | Where-Object { $_.Name -eq $PersonalName }).Count -gt 0)
    $pick = $null
    if ($want -eq 'personal') { $pick = $PersonalName }
    elseif ($want -eq 'main') { if (Test-MainExists) { $pick = $MainName } }
    elseif ($want) { foreach ($c in $custom) { if ($c.Name -eq $want) { $pick = $c } } }
    if ($pick -eq $null) {
        if (Test-MainExists) { $pick = $MainName }
        elseif ($custom.Count -eq 1 -and -not $hasPers) { $pick = $custom[0] }
        else { $pick = $PersonalName }
    }
    $script:IsCustom = $false; $script:IsPersonal = $false
    $script:OverlayNames = $BaseOverlay
    if ($pick -is [string] -and $pick -eq $MainName) {
        $script:SuppName = $MainName; $script:SuppTitle = $MainTitle; $script:TargetLabel = '한글화 보충'
    } elseif ($pick -is [string]) {
        $script:SuppName = $PersonalName; $script:SuppTitle = $PersonalTitle; $script:TargetLabel = '개인용 번역'; $script:IsPersonal = $true
    } else {
        $script:SuppName = $pick.Name; $script:SuppTitle = $pick.Title; $script:TargetLabel = $pick.Title; $script:IsCustom = $true
        $script:OverlayNames = @($BaseOverlay) + @($pick.Name)
    }
}

# 작업 대상별 설정 (설정 6~12): 키@작업대상 = Y/N
# 기본값: 한글화 보충은 모두 켬, 개인용 번역은 포크·삭제키만 끔, 직접 만든 번역 모드는 체인지로그만 켬, 비교파일은 모두 끔
$TargetOptKeys = @('조건부', '체인지로그', '의존성', '겹침', '포크', '삭제키', '비교파일')
$CompareFileName = '겹치는 번역 비교.txt'
$OldCompareFileName = 'SimpleKoreanLocale 비교.txt'   # 1.4의 비교 파일 이름 (있으면 지움)
$script:OthVer = @{}   # 비교한 다른 번역 모드 -> 버전 (비교 파일에 적음)
function Test-TargetOpt([string]$Key, $Set) {
    if ($Set -eq $null) { $Set = Load-Settings }
    $v = [string]$Set["$Key@$SuppName"]
    if ($v -ne 'Y' -and $v -ne 'N') {
        $v = 'Y'
        if ($IsCustom -and $Key -ne '체인지로그') { $v = 'N' }
        if (($Key -eq '포크' -or $Key -eq '삭제키') -and $SuppName -ne $MainName) { $v = 'N' }
        if ($Key -eq '비교파일') { $v = 'N' }
    }
    return ($v -eq 'Y')
}

$ToolDir = Split-Path -Parent $env:LOC_SCRIPT
function Get-WorkDir { return (Join-Path $ToolDir '작업 중인 모드') }
$script:LastModsDir = $null
$script:Merged = $false
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Read-TextUtf8([string]$Path) {
    return [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)
}

function Write-TextUtf8([string]$Path, [string]$Text) {
    [IO.File]::WriteAllText($Path, $Text, $Utf8NoBom)
}

function Parse-Cfg([string]$Text) {
    $list = New-Object System.Collections.Generic.List[object]
    $section = ''
    $Text = $Text.TrimStart([char]0xFEFF)
    foreach ($raw in ($Text -split "`r?`n")) {
        $line = $raw.TrimStart()
        if ($line.Length -eq 0) { continue }
        $c = $line[0]
        if ($c -eq ';' -or $c -eq '#') { continue }
        if ($c -eq '[') {
            $end = $line.IndexOf(']')
            if ($end -gt 0) { $section = $line.Substring(1, $end - 1).Trim() }
            continue
        }
        $eq = $line.IndexOf('=')
        if ($eq -le 0) { continue }
        $key = $line.Substring(0, $eq).Trim()
        if ($key.Length -eq 0) { continue }
        $val = $line.Substring($eq + 1)
        $fk = if ($section -eq '') { $key } else { "$section.$key" }
        $list.Add([pscustomobject]@{ Section = $section; Key = $key; Value = $val; FullKey = $fk })
    }
    return ,$list
}

function Read-EntryText($Entry) {
    $s = $Entry.Open()
    try {
        $r = New-Object IO.StreamReader($s, [Text.Encoding]::UTF8, $true)
        try { return $r.ReadToEnd() } finally { $r.Dispose() }
    } finally { $s.Dispose() }
}

function Compare-Ver([string]$A, [string]$B) {
    try { return ([version]$A).CompareTo([version]$B) } catch { return [string]::CompareOrdinal($A, $B) }
}

function Read-ZipMod([string]$Path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $infoEntry = $null; $best = $null
        foreach ($e in $zip.Entries) {
            $n = $e.FullName.Replace('\', '/')
            if ($n -match '^(?:[^/]+/)?info\.json$') {
                if ($best -eq $null -or $n.Length -lt $best.Length) { $best = $n; $infoEntry = $e }
            }
        }
        if ($infoEntry -eq $null) { return $null }
        $prefix = $best.Substring(0, $best.Length - 'info.json'.Length)
        $json = (Read-EntryText $infoEntry) | ConvertFrom-Json
        if (-not $json.name) { return $null }
        return [pscustomobject]@{ Name = [string]$json.name; Version = [string]$json.version; Path = $Path; IsZip = $true; Prefix = $prefix; Title = [string]$json.title; Description = [string]$json.description; Deps = @($json.dependencies); IsOfficial = $false }
    } finally { $zip.Dispose() }
}

function Read-DirMod([string]$Path) {
    $info = Join-Path $Path 'info.json'
    if (-not (Test-Path -LiteralPath $info)) { return $null }
    $json = (Read-TextUtf8 $info) | ConvertFrom-Json
    if (-not $json.name) { return $null }
    return [pscustomobject]@{ Name = [string]$json.name; Version = [string]$json.version; Path = $Path; IsZip = $false; Prefix = ''; Title = [string]$json.title; Description = [string]$json.description; Deps = @($json.dependencies); IsOfficial = $false }
}

function Get-ModSources([string]$ModsDir) {
    $found = @{}
    foreach ($item in (Get-ChildItem -LiteralPath $ModsDir -Force)) {
        try {
            $m = $null
            if (-not $item.PSIsContainer -and $item.Extension -ieq '.zip') { $m = Read-ZipMod $item.FullName }
            elseif ($item.PSIsContainer) { $m = Read-DirMod $item.FullName }
            if ($m -eq $null) { continue }
            if ($found.ContainsKey($m.Name)) {
                if ((Compare-Ver $m.Version $found[$m.Name].Version) -le 0) { continue }
            }
            $found[$m.Name] = $m
        } catch {
            Write-Host "  [경고] 읽기 실패: $($item.Name) - $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
    return $found
}

function Get-LocaleFiles($Mod, [string]$Lang) {
    $out = New-Object System.Collections.Generic.List[object]
    if ($Mod.IsZip) {
        $zip = [IO.Compression.ZipFile]::OpenRead($Mod.Path)
        try {
            $pat = '^' + [regex]::Escape($Mod.Prefix) + 'locale/' + $Lang + '/([^/]+)\.cfg$'
            foreach ($e in $zip.Entries) {
                $n = $e.FullName.Replace('\', '/')
                $mt = [regex]::Match($n, $pat, [Text.RegularExpressions.RegexOptions]::IgnoreCase)
                if ($mt.Success) { $out.Add([pscustomobject]@{ File = $mt.Groups[1].Value; Text = (Read-EntryText $e) }) }
            }
        } finally { $zip.Dispose() }
    } else {
        $dir = Join-Path $Mod.Path ("locale\" + $Lang)
        if (Test-Path -LiteralPath $dir) {
            foreach ($f in (Get-ChildItem -LiteralPath $dir -Filter '*.cfg' -File)) {
                $out.Add([pscustomobject]@{ File = $f.BaseName; Text = (Read-TextUtf8 $f.FullName) })
            }
        }
    }
    $sorted = New-Object System.Collections.Generic.List[object]
    foreach ($x in ($out | Sort-Object File)) { $sorted.Add($x) }
    return ,$sorted
}

# 번역 파일 이름에서 모드 이름 찾기: 앞의 '_'와 끝의 '_버전'을 떼고 설치된 모드 이름과 비교
function Get-ModFromFile([string]$FileBase, $All) {
    $candidates = New-Object System.Collections.Generic.List[string]
    $candidates.Add($FileBase)
    $b = $FileBase.TrimStart('_')
    $candidates.Add($b)
    $candidates.Add(($b -replace '_\d+(\.\d+)*$', ''))
    foreach ($c in $candidates) {
        if ($c.Length -gt 0 -and $All.ContainsKey($c)) { return $All[$c].Name }
    }
    return $null
}

# 번역할 내용이 없는 값인지 판단: 매개변수, 참조, 태그, 줄바꿈, 숫자, 기호를 빼고
# 한 글자 또는 4자 이하 대문자 약어만 남으면 번역할 것이 없다고 봄 (예: __1__%, x__1__, __1__ MJ, ID, P.U.M.P.)
# 단, OK, ON, OFF 같은 일반 단어는 대문자로 써도 번역할 문구로 봄
$CapsWords = [System.Collections.Generic.HashSet[string]]::new([string[]]@(
    'OK', 'ON', 'OFF', 'YES', 'NO', 'AUTO', 'ALL', 'NONE', 'MAX', 'MIN', 'STOP', 'GO', 'HELP',
    'SAVE', 'LOAD', 'OPEN', 'EXIT', 'BACK', 'NEXT', 'EDIT', 'COPY', 'SET', 'ADD', 'UP', 'DOWN'
), [StringComparer]::Ordinal)
function Test-NoText([string]$Value) {
    $v = $Value
    $v = [regex]::Replace($v, '__(?:ITEM|ENTITY|FLUID|TILE|RECIPE|TECHNOLOGY|EQUIPMENT|CONTROL|CONTROL_MODIFIER|ALT_CONTROL|ENEMY|ENTITY_TYPE|SPACE_LOCATION|PLANET|ITEM_GROUP|QUALITY|VIRTUAL_SIGNAL|REMARK_COLOR_BEGIN|REMARK_COLOR_END)__.*?__', ' ')
    $v = [regex]::Replace($v, '__[A-Za-z0-9_]+?__', ' ')
    $v = [regex]::Replace($v, '\[[^\]]*\]', ' ')
    $v = $v.Replace('\n', ' ')
    foreach ($m in [regex]::Matches($v, '\p{L}+')) {
        $t = $m.Value
        if ($t.Length -eq 1) { continue }
        if ($t -cmatch '^[A-Z]{2,4}$' -and -not $CapsWords.Contains($t)) { continue }
        return $false
    }
    return $true
}

# 번역제외.txt 읽기: 한 줄에 "모드이름 섹션.키", # 또는 ; 로 시작하면 주석
function Load-Exclusions([string]$Path) {
    $set = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    if (Test-Path -LiteralPath $Path) {
        foreach ($line in [IO.File]::ReadAllLines($Path, [Text.Encoding]::UTF8)) {
            $l = $line.Trim().TrimStart([char]0xFEFF)
            if ($l.Length -eq 0 -or $l.StartsWith('#') -or $l.StartsWith(';')) { continue }
            $p = $l -split '\s+', 2
            if ($p.Count -lt 2) { continue }
            [void]$set.Add($p[0] + $US + $p[1].Trim())
        }
    }
    return ,$set
}

# 번역 출처 표시 이름 (보충 모드는 한글 이름으로)
function Get-SrcLabel([string]$Name) {
    if ($Name -eq $MainName) { return '한글화 보충' }
    if ($Name -eq $PersonalName) { return '개인용 번역' }
    return $Name
}

# 끌어다 놓은 것이 모드 하나(info.json이 있는 폴더 또는 모드 zip)인지 확인
function Get-DroppedMod([string]$DropArg) {
    if (-not $DropArg -or -not (Test-Path -LiteralPath $DropArg)) { return $null }
    $item = Get-Item -LiteralPath $DropArg -Force
    if (-not $item.PSIsContainer) {
        if ($item.Extension -ine '.zip') { throw "모드 폴더, 모드 zip, mods 폴더만 끌어다 놓을 수 있습니다: $DropArg" }
        $m = Read-ZipMod $item.FullName
        if ($m -eq $null) { throw "모드 zip이 아닙니다 (info.json 없음): $DropArg" }
        return $m
    }
    return (Read-DirMod $item.FullName)
}

function Resolve-ModsDir([string]$DropArg) {
    if ($DropArg) {
        foreach ($c in @($DropArg, (Join-Path $DropArg 'mods'))) {
            if (Test-Path -LiteralPath (Join-Path $c 'mod-list.json')) { return (Resolve-Path -LiteralPath $c).ProviderPath }
        }
        throw "끌어다 놓은 폴더가 모드 폴더(info.json)도 mods 폴더(mod-list.json)도 아닙니다: $DropArg"
    }
    $def = Join-Path $env:APPDATA 'Factorio\mods'
    if (Test-Path -LiteralPath (Join-Path $def 'mod-list.json')) { return $def }
    throw "기본 mods 폴더를 찾지 못했습니다: $def`n팩토리오 mods 폴더를 이 파일 위에 끌어다 놓아 실행하세요."
}

# 팩토리오 설치 폴더의 data 찾기 (Steam 라이브러리, 기본 설치 위치)
function Find-DataDir {
    $cands = New-Object System.Collections.Generic.List[string]
    $steamRoots = New-Object System.Collections.Generic.List[string]
    foreach ($rk in @(@('HKCU:\Software\Valve\Steam', 'SteamPath'), @('HKLM:\SOFTWARE\WOW6432Node\Valve\Steam', 'InstallPath'), @('HKLM:\SOFTWARE\Valve\Steam', 'InstallPath'))) {
        try {
            $v = (Get-ItemProperty -LiteralPath $rk[0] -Name $rk[1] -ErrorAction Stop).($rk[1])
            if ($v) { $steamRoots.Add(($v -replace '/', '\')) }
        } catch { }
    }
    if (${env:ProgramFiles(x86)}) { $steamRoots.Add((Join-Path ${env:ProgramFiles(x86)} 'Steam')) }
    if ($env:ProgramFiles) { $steamRoots.Add((Join-Path $env:ProgramFiles 'Steam')) }
    foreach ($root in $steamRoots) {
        $cands.Add((Join-Path $root 'steamapps\common\Factorio\data'))
        $vdf = Join-Path $root 'steamapps\libraryfolders.vdf'
        if (Test-Path -LiteralPath $vdf) {
            foreach ($m in [regex]::Matches((Read-TextUtf8 $vdf), '"path"\s+"([^"]+)"')) {
                $lib = $m.Groups[1].Value.Replace('\\', '\')
                $cands.Add((Join-Path $lib 'steamapps\common\Factorio\data'))
            }
        }
    }
    if ($env:ProgramFiles) { $cands.Add((Join-Path $env:ProgramFiles 'Factorio\data')) }
    foreach ($c in $cands) {
        if (Test-Path -LiteralPath (Join-Path $c 'base\locale')) { return $c }
    }
    return $null
}

function Get-DepName([string]$Dep) {
    $d = $Dep.Trim()
    if ($d.StartsWith('!')) { return $null }
    if ($d.StartsWith('(?)')) { $d = $d.Substring(3) }
    elseif ($d.StartsWith('?') -or $d.StartsWith('~') -or $d.StartsWith('+')) { $d = $d.Substring(1) }
    $d = $d.Trim()
    $m = [regex]::Match($d, '^(.+?)\s*(?:[<>=]=?.*)?$')
    if ($m.Success) { $d = $m.Groups[1].Value.Trim() }
    if ($d.Length -eq 0) { return $null }
    return $d
}

# 이름/설명이 게임 개체(아이템, 개체, 기술 등)에 붙는 섹션인지 확인
$ProtoBases = [System.Collections.Generic.HashSet[string]]::new([string[]]@('item', 'entity', 'equipment', 'fluid', 'recipe', 'technology', 'tile', 'item-group', 'virtual-signal', 'space-location', 'asteroid-chunk', 'quality', 'autoplace-control', 'tips-and-tricks-item', 'shortcut', 'fuel-category', 'ammo-category', 'achievement', 'surface', 'surface-property', 'module-category', 'recipe-category'), [StringComparer]::Ordinal)
function Get-ProtoName([string]$FullKey) {
    $i = $FullKey.IndexOf('.')
    if ($i -le 0) { return $null }
    $m = [regex]::Match($FullKey.Substring(0, $i), '^(.+)-(name|description|factoriopedia-description)$')
    if (-not $m.Success -or -not $ProtoBases.Contains($m.Groups[1].Value)) { return $null }
    return $FullKey.Substring($i + 1)
}

# 모드가 의존하는 모드 전체 (모든 모드는 core, base에 의존)
function Get-Closure([string]$Name) {
    if ($script:closure.ContainsKey($Name)) { return ,$script:closure[$Name] }
    $set = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $script:closure[$Name] = $set
    $direct = New-Object System.Collections.Generic.List[string]
    if ($Name -ne 'core') { $direct.Add('core') }
    if ($Name -ne 'core' -and $Name -ne 'base') { $direct.Add('base') }
    if ($script:depOf.ContainsKey($Name)) {
        foreach ($d in @($script:depOf[$Name].Deps)) {
            if ($d) { $dn = Get-DepName ([string]$d); if ($dn) { $direct.Add($dn) } }
        }
    }
    foreach ($d in $direct) {
        if ($set.Add($d)) { foreach ($y in (Get-Closure $d)) { [void]$set.Add($y) } }
    }
    return ,$set
}

# 다른 출처(기본 게임이나 다른 모드)의 문구를 바꾸는 키인지 확인
#   P: 게임 개체 문구 -> 이 모드가 켜져 있을 때만 적용 (조건부)
#   W: 엔진·스크립트 문구 -> 조건을 걸 수 없어 항상 적용 (주의)
function Get-Overlap([string]$Mod, [string]$FullKey, [string]$Value) {
    $pn = Get-ProtoName $FullKey
    $isProto = ($pn -ne $null)
    $diff = New-Object System.Collections.Generic.List[string]
    $others = 0
    if ($script:enSrc.ContainsKey($FullKey)) {
        foreach ($x in $script:enSrc[$FullKey]) {
            if ($x.Mod -eq $Mod) { continue }
            $others++
            if ($x.Value -cne $Value -and -not $diff.Contains($x.Mod)) {
                $cl = Get-Closure $x.Mod
                if (-not $cl.Contains($Mod)) { $diff.Add($x.Mod) }
            }
        }
    }
    if ($diff.Count -gt 0) {
        $k = 'W'; if ($isProto) { $k = 'P' }
        return [pscustomobject]@{ Kind = $k; From = ($diff -join ', ') }
    }
    # 이 모드에만 있는 키지만, 같은 이름의 개체가 다른 출처에도 있으면 (예: 기본 게임 레시피에 이름을 새로 붙이는 키)
    if ($isProto -and $others -eq 0 -and $script:protoOwners.ContainsKey($pn)) {
        $sh = New-Object System.Collections.Generic.List[string]
        foreach ($o in $script:protoOwners[$pn]) {
            if ($o -eq $Mod) { continue }
            $cl = Get-Closure $o
            if (-not $cl.Contains($Mod)) { $sh.Add($o) }
        }
        if ($sh.Count -gt 0) { return [pscustomobject]@{ Kind = 'P'; From = ($sh -join ', ') } }
    }
    return $null
}

# ===== 설정 (추출 형식, 사전 추천) =====
function Load-Settings {
    $set = @{ '대상' = 'on'; '형식' = 'csv'; '사전추천' = 'Y'; '모드이름' = 'Y'; '백업개수' = '5'; '추출보관' = '10'; '병합보관' = '10' }
    $path = Join-Path $ToolDir '.데이터\설정.txt'
    if (Test-Path -LiteralPath $path) {
        foreach ($line in [IO.File]::ReadAllLines($path, [Text.Encoding]::UTF8)) {
            $i = $line.IndexOf('=')
            if ($i -gt 0) { $set[$line.Substring(0, $i).Trim()] = $line.Substring($i + 1).Trim() }
        }
    }
    return $set
}

function Save-Settings($Set) {
    $dir = Join-Path $ToolDir '.데이터'
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
    $sb = New-Object System.Text.StringBuilder
    foreach ($k in ($Set.Keys | Sort-Object)) { [void]$sb.Append("$k=$($Set[$k])`r`n") }
    Write-TextUtf8 (Join-Path $dir '설정.txt') $sb.ToString()
}

# 같은 상위 폴더의 한글화 번역 사전에서 glossary.json 찾기
function Find-Glossary {
    $parent = Split-Path -Parent $ToolDir
    if (-not $parent) { return $null }
    foreach ($d in (Get-ChildItem -LiteralPath $parent -Directory -ErrorAction SilentlyContinue)) {
        # 사전만들기 1.2부터는 번역사전\.데이터 안에 있음 (예전 위치도 봄)
        foreach ($rel in @('번역사전\.데이터\glossary.json', '번역사전\glossary.json')) {
            $p = Join-Path $d.FullName $rel
            if (Test-Path -LiteralPath $p) { return $p }
        }
    }
    return $null
}

# 사전: 영어 원문 -> 번역 (대소문자 무시)
function Load-Glossary([string]$Path) {
    $dict = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)
    $json = (Read-TextUtf8 $Path) | ConvertFrom-Json
    foreach ($p in $json.PSObject.Properties) {
        $ko = [string]$p.Value.ko
        if ($ko) { $dict[$p.Name] = $ko }
    }
    return ,$dict
}

function Get-Suggestion($Glossary, [string]$En) {
    if ($Glossary -eq $null) { return '' }
    $t = $En.Trim()
    if ($Glossary.ContainsKey($t)) { return $Glossary[$t] }
    # [color=...] 같은 서식을 지우고 한 번 더
    $t2 = ([regex]::Replace([regex]::Replace($t, '\[/?[a-z\-]+(=[^\]]*)?\]', ''), '\s{2,}', ' ')).Trim()
    if ($t2 -ne $t -and $Glossary.ContainsKey($t2)) { return $Glossary[$t2] }
    return ''
}

# 사전으로 미리 채우는 이름류 섹션 (한글화 번역 사전이 모으는 섹션과 같음)
$FillSections = [System.Collections.Generic.HashSet[string]]::new([string[]]@(
    'item-name', 'entity-name', 'technology-name', 'fluid-name', 'recipe-name',
    'equipment-name', 'tile-name', 'item-group-name', 'virtual-signal-name', 'space-location-name'
), [StringComparer]::Ordinal)

function Csv-Field([string]$s) { return '"' + $s.Replace('"', '""') + '"' }

# 설정 값 이름 (화면 표시용)
function Get-SettingText($Set, [string]$Key) {
    switch ($Key) {
        '대상' { if ($Set['대상'] -eq 'all') { return 'mods 폴더의 모든 모드 (비활성화된 모드 포함)' } else { return '활성화된 모드만' } }
        '형식' { if ($Set['형식'] -eq 'csv') { return 'csv (엑셀 등으로 번역)' } else { return 'cfg (메모장으로 번역)' } }
        '사전추천' {
            switch ([string]$Set['사전추천']) { 'N' { return '쓰지 않음' } 'F' { return '사전 번역으로 미리 채우기 (이름류만)' } default { return '추천만 표시' } }
        }
        '모드이름' { if ($Set['모드이름'] -eq 'N') { return '안 함' } else { return '함' } }
        { $_ -in @('백업개수', '추출보관', '병합보관') } {
            $v = Get-KeepCount $Set $Key
            if ($v -eq 0) { return '0 (지우지 않음)' }
            return "${v}개"
        }
    }
    return ''
}

# 추출 설정 읽기 (메뉴 6에서 바꿈). 사전을 쓰는 설정이면 사전도 읽음
function Get-ExtractOptions {
    $set = Load-Settings
    $fmt = 'cfg'; if ($set['형식'] -eq 'csv') { $fmt = 'csv' }
    $use = [string]$set['사전추천']; if ($use -ne 'N' -and $use -ne 'F') { $use = 'Y' }
    $useM = ($set['모드이름'] -ne 'N')
    Write-Host ''
    $gloss = $null
    if ($use -ne 'N') {
        $gp = Find-Glossary
        if (-not $gp) { Write-Host '  [참고] 한글화 번역 사전을 찾지 못해 사전 없이 추출합니다.' -ForegroundColor DarkGray }
        else {
            try { $gloss = Load-Glossary $gp; Write-Host "번역 사전: $gp (용어 $($gloss.Count)개)" }
            catch { Write-Host "  [경고] 번역 사전을 읽지 못해 사전 없이 추출합니다: $($_.Exception.Message)" -ForegroundColor Yellow }
        }
    }
    Write-Host ''
    $fill = ($gloss -ne $null -and $use -eq 'F')
    return [pscustomobject]@{ Format = $fmt; Glossary = $gloss; Fill = $fill; ModNames = $useM; AllMods = ($set['대상'] -eq 'all') }
}

# 메뉴에 붙이는 짧은 설정 요약
function Get-SettingsSummary {
    $set = Load-Settings
    $t = '활성화된 모드만'; if ($set['대상'] -eq 'all') { $t = '모든 모드' }
    $f = 'cfg'; if ($set['형식'] -eq 'csv') { $f = 'csv' }
    $d = '사전 추천'
    if ($set['사전추천'] -eq 'N') { $d = '사전 안 씀' } elseif ($set['사전추천'] -eq 'F') { $d = '사전 채우기' }
    $m = '모드 이름 추출'; if ($set['모드이름'] -eq 'N') { $m = '모드 이름 미추출' }
    return "$t / $f / $d / $m"
}

# 메뉴 6: 설정 (1~5 공통, 6~12 작업 대상마다 따로)
function Invoke-Settings {
    $set = Load-Settings
    $hasDict = [bool](Find-Glossary)
    $onoff = { param($k) if (Test-TargetOpt $k $set) { '켬' } else { '끔' } }
    $dupWith = '다른 번역 모드, 모드 자체 번역'
    if ($SuppName -ne $MainName) { $dupWith = '다른 번역 모드, 한글화 보충, 모드 자체 번역' }
    while ($true) {
        Write-Host '설정'
        Write-Host '─ 공통 ─'
        Write-Opt "  1  추출할 모드 (현재: $(Get-SettingText $set '대상'))"
        Write-Host '       추출할 때 검사할 모드' -ForegroundColor DarkGray
        Write-Opt "  2  추출 형식 (현재: $(Get-SettingText $set '형식'))"
        Write-Host '       번역할 파일 형식: 메모장으로 고치는 cfg, 엑셀 등으로 고치는 csv' -ForegroundColor DarkGray
        $dn = ''; if (-not $hasDict) { $dn = ', 사전을 찾지 못함' }
        Write-Opt "  3  사전 사용 (현재: $(Get-SettingText $set '사전추천')$dn)"
        Write-Host '       한글화 번역 사전의 번역을 추천하거나 미리 채움' -ForegroundColor DarkGray
        Write-Opt "  4  모드 이름과 설명 추출 (현재: $(Get-SettingText $set '모드이름'))"
        Write-Host '       모드 목록에 보이는 모드 이름과 설명도 번역할 문구로 뽑음' -ForegroundColor DarkGray
        Write-Opt "  5  백업 보관 개수 (현재: 번역 모드 $(Get-KeepCount $set '백업개수') / 이전 추출 결과 $(Get-KeepCount $set '추출보관') / 병합한 번역 $(Get-KeepCount $set '병합보관'))"
        Write-Host '       보관 폴더에 남길 개수 (넘으면 오래된 것부터 지움)' -ForegroundColor DarkGray
        Write-Host ''
        Write-Host "─ $TargetLabel 설정 (작업 대상마다 따로 저장, 메인 메뉴 5에서 대상 변경) ─"
        Write-Opt "  6  조건부 번역 (현재: $(& $onoff '조건부'))"
        Write-Host '       다른 모드의 문구를 바꾸는 번역은 그 모드가 활성화되어 있을 때만 적용' -ForegroundColor DarkGray
        Write-Opt "  7  체인지로그 자동 기입 (현재: $(& $onoff '체인지로그'))"
        Write-Host '       병합할 때 changelog.txt에 모드별 번역 변경 사항을 자동으로 씀' -ForegroundColor DarkGray
        Write-Opt "  8  info.json 의존성 자동 관리 (현재: $(& $onoff '의존성'))"
        Write-Host '       번역한 모드를 info.json의 dependencies에 선택 의존성으로 넣음' -ForegroundColor DarkGray
        Write-Opt "  9  겹치는 번역 확인 (현재: $(& $onoff '겹침'))"
        Write-Host "       추출할 때 ${dupWith}와(과) 겹치는 번역을 찾고, 병합할 때 정리할지 물음" -ForegroundColor DarkGray
        Write-Opt "  10 포크 모드 번역 확인 (현재: $(& $onoff '포크'))"
        Write-Host '       포크 모드가 원래 모드의 번역을 그대로 쓰는 키를 찾아 영어와 비교할 수 있게 보여 줌' -ForegroundColor DarkGray
        Write-Opt "  11 삭제된 번역 키 확인 (현재: $(& $onoff '삭제키'))"
        Write-Host '       번역에는 남아 있지만 원본 모드에서 없어진 키를 요약.txt에 보여 줌' -ForegroundColor DarkGray
        Write-Opt "  12 모드 파일에 겹치는 번역 넣기 (현재: $(& $onoff '비교파일'))"
        Write-Host "       모드 폴더에 `"$CompareFileName`"을 넣음 (번역이 다른 키 목록, 9가 켜져 있을 때만)" -ForegroundColor DarkGray
        $a = ([string](Read-Host '번호를 고르면 바꿉니다 (Enter: 끝내기)')).Trim()
        Write-Host ''
        if ($a -eq '') { break }
        $b = $null
        switch ($a) {
            '1' {
                Write-Host '추출할 모드'
                Write-Opt '  1  활성화된 모드만'
                Write-Opt '  2  mods 폴더의 모든 모드 (비활성화된 모드 포함)'
                $b = ([string](Read-Host '번호 (그 외: 그대로)')).Trim()
                if ($b -eq '1') { $set['대상'] = 'on' } elseif ($b -eq '2') { $set['대상'] = 'all' }
            }
            '2' {
                Write-Host '추출 형식'
                Write-Opt '  1  csv (엑셀 등으로 번역)'
                Write-Opt '  2  cfg (메모장으로 번역)'
                $b = ([string](Read-Host '번호 (그 외: 그대로)')).Trim()
                if ($b -eq '1') { $set['형식'] = 'csv'; $set['형식선택'] = 'Y' } elseif ($b -eq '2') { $set['형식'] = 'cfg'; $set['형식선택'] = 'Y' }
            }
            '3' {
                Write-Host '사전 사용'
                Write-Opt '  1  쓰지 않음'
                Write-Opt '  2  추천만 표시'
                Write-Opt '  3  사전 번역으로 미리 채우기 (이름류만)'
                $b = ([string](Read-Host '번호 (그 외: 그대로)')).Trim()
                if ($b -eq '1') { $set['사전추천'] = 'N' } elseif ($b -eq '2') { $set['사전추천'] = 'Y' } elseif ($b -eq '3') { $set['사전추천'] = 'F' }
            }
            '4' {
                Write-Host '모드 이름과 설명 추출'
                Write-Opt '  1  함'
                Write-Opt '  2  안 함'
                $b = ([string](Read-Host '번호 (그 외: 그대로)')).Trim()
                if ($b -eq '1') { $set['모드이름'] = 'Y' } elseif ($b -eq '2') { $set['모드이름'] = 'N' }
            }
            '5' {
                while ($true) {
                    Write-Host '백업 보관 개수 (0이면 지우지 않음)'
                    Write-Host '  보관 폴더에 이 개수보다 많아지면 오래된 것부터 지웁니다.'
                    Write-Opt "  1  번역 모드 백업: $(Get-SettingText $set '백업개수')   (병합하거나 가져올 때마다 생김)"
                    Write-Opt "  2  이전 추출 결과: $(Get-SettingText $set '추출보관')   (추출을 다시 할 때 예전 결과)"
                    Write-Opt "  3  병합한 번역: $(Get-SettingText $set '병합보관')   (병합을 마친 추출 결과)"
                    $k = ([string](Read-Host '번호를 고르세요 (Enter: 돌아가기)')).Trim()
                    $key = $null
                    if ($k -eq '1') { $key = '백업개수' } elseif ($k -eq '2') { $key = '추출보관' } elseif ($k -eq '3') { $key = '병합보관' }
                    if ($key -eq $null) { break }
                    $b = ([string](Read-Host '개수 (0: 지우지 않음, 그 외: 그대로)')).Trim()
                    $v = 0
                    if ([int]::TryParse($b, [ref]$v) -and $v -ge 0 -and $v -le 999) { $set[$key] = [string]$v }
                    Write-Host ''
                }
            }
            { $_ -in @('6', '7', '8', '9', '10', '11', '12') } {
                $key = $TargetOptKeys[[int]$a - 6]
                $nm = @('조건부 번역', '체인지로그 자동 기입', 'info.json 의존성 자동 관리', '겹치는 번역 확인', '포크 모드 번역 확인', '삭제된 번역 키 확인', '모드 파일에 겹치는 번역 넣기')[[int]$a - 6]
                Write-Host "$nm ($TargetLabel)"
                Write-Opt '  1  켬'
                Write-Opt '  2  끔'
                $b = ([string](Read-Host '번호 (그 외: 그대로)')).Trim()
                if ($b -eq '1') { $set["$key@$SuppName"] = 'Y' } elseif ($b -eq '2') { $set["$key@$SuppName"] = 'N' }
            }
            default { Write-Host '번호를 다시 고르세요.' }
        }
        Save-Settings $set
        Write-Host ''
    }
    Write-Host '설정을 저장했습니다.'
}

function Load-Snapshot([string]$Path) {
    $snap = @{}
    if (Test-Path -LiteralPath $Path) {
        foreach ($line in [IO.File]::ReadAllLines($Path, [Text.Encoding]::UTF8)) {
            $p = $line.Split([char[]]@($US), 3)
            if ($p.Count -lt 3) { continue }
            if (-not $snap.ContainsKey($p[0])) { $snap[$p[0]] = New-Object 'System.Collections.Generic.Dictionary[string,string]' }
            $snap[$p[0]][$p[1]] = $p[2]
        }
    }
    return $snap
}

function Save-Snapshot([string]$Path, $Snap) {
    $dir = Split-Path -Parent $Path
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $sb = New-Object System.Text.StringBuilder
    foreach ($mod in ($Snap.Keys | Sort-Object)) {
        foreach ($kv in $Snap[$mod].GetEnumerator()) {
            [void]$sb.Append($mod).Append($US).Append($kv.Key).Append($US).Append($kv.Value).Append("`r`n")
        }
    }
    Write-TextUtf8 $Path $sb.ToString()
}

# 화면 표시 폭 (한글 등 전각 문자는 2칸)
function Get-DispWidth([string]$S) {
    $w = 0
    foreach ($ch in $S.ToCharArray()) {
        $c = [int]$ch
        if (($c -ge 0x1100 -and $c -le 0x115F) -or ($c -ge 0x2E80 -and $c -le 0xA4CF) -or ($c -ge 0xAC00 -and $c -le 0xD7A3) -or ($c -ge 0xF900 -and $c -le 0xFAFF) -or ($c -ge 0xFF00 -and $c -le 0xFF60)) { $w += 2 } else { $w += 1 }
    }
    return $w
}

# 두 번역에서 달라진 단어만 뽑기 (예: "영양수 → 영앙수, 엑조티시아 → 엑소티시아"). 차이가 너무 많으면 빈 문자열
function Get-WordDiff([string]$A, [string]$B) {
    $wa = @($A -split ' ' | Where-Object { $_ -ne '' })
    $wb = @($B -split ' ' | Where-Object { $_ -ne '' })
    $n = $wa.Count; $m = $wb.Count
    if ($n -eq 0 -or $m -eq 0 -or $n * $m -gt 40000) { return '' }
    # 1차원 배열로 LCS 표 만들기 (칸 [i, j] = i * w + j)
    $w = $m + 1
    $dp = New-Object 'int[]' (($n + 1) * $w)
    for ($i = $n - 1; $i -ge 0; $i--) {
        for ($j = $m - 1; $j -ge 0; $j--) {
            if ($wa[$i] -ceq $wb[$j]) { $dp[$i * $w + $j] = $dp[($i + 1) * $w + $j + 1] + 1 }
            else {
                $down = $dp[($i + 1) * $w + $j]; $right = $dp[$i * $w + $j + 1]
                if ($down -ge $right) { $dp[$i * $w + $j] = $down } else { $dp[$i * $w + $j] = $right }
            }
        }
    }
    # 문장 대부분이 같을 때만 (같은 단어가 절반 미만이면 위아래 비교가 더 쉬움)
    $big = $n; if ($m -gt $big) { $big = $m }
    if ($dp[0] * 2 -lt $big) { return '' }
    $pairs = New-Object System.Collections.Generic.List[string]
    $i = 0; $j = 0; $ra = @(); $rb = @(); $tooLong = $false
    $flush = {
        if ($ra.Count -gt 0 -or $rb.Count -gt 0) {
            $l = ($ra -join ' '); $r = ($rb -join ' ')
            if ($l -eq '') { $l = '(없음)' }; if ($r -eq '') { $r = '(없음)' }
            if ($l.Length -gt 40 -or $r.Length -gt 40) { $tooLong = $true }
            $pairs.Add("$l → $r")
        }
    }
    while ($i -lt $n -or $j -lt $m) {
        if ($i -lt $n -and $j -lt $m -and $wa[$i] -ceq $wb[$j]) {
            . $flush; $ra = @(); $rb = @(); $i++; $j++
        } elseif ($j -lt $m -and ($i -ge $n -or $dp[$i * $w + $j + 1] -ge $dp[($i + 1) * $w + $j])) {
            $rb += $wb[$j]; $j++
        } else {
            $ra += $wa[$i]; $i++
        }
    }
    . $flush
    $txt = $pairs -join ', '
    if ($tooLong -or $pairs.Count -eq 0 -or $pairs.Count -gt 4 -or $txt.Length -gt 120) { return '' }
    return $txt
}

# 겹치는 번역 항목의 다른 번역들 (Src와 Other에 RS로 이어 붙인 것을 나눔)
function Get-OthPairs($D) {
    $ss = ([string]$D.Src).Split($RS)
    $vs = ([string]$D.Other).Split($RS)
    $r = New-Object System.Collections.Generic.List[object]
    for ($k = 0; $k -lt $vs.Count; $k++) {
        $sl = '다른 번역 모드'; $sf = ''; $si = '1'
        if ($k -lt $ss.Count -and $ss[$k]) {
            $sp = $ss[$k].Split($GS)
            $sl = $sp[0]
            if ($sp.Count -ge 3) { $sf = $sp[1]; $si = $sp[2] }
        }
        $r.Add([pscustomobject]@{ Src = $sl; Val = $vs[$k]; File = $sf; Inst = $si })
    }
    return ,$r
}

# 다른 번역 줄과 [차이] 줄 (다른 번역마다)
function Add-OthLines($Sb, $D, $Pad, [string[]]$Only = $null, [bool]$NoInst = $false) {
    foreach ($o in (Get-OthPairs $D)) {
        if ($Only -ne $null -and $Only -notcontains $o.Src) { continue }
        $note = ''
        if ($o.File -and $o.File -ne $D.Mod) {
            if ($o.Inst -eq '0' -and -not $NoInst) { $note = "   ($($o.File) 파일, 설치 안 됨)" } else { $note = "   ($($o.File) 파일)" }
        }
        [void]$Sb.Append('    ' + (& $Pad "[$($o.Src)]") + $o.Val + $note + "`r`n")
        if ($o.Val.Trim() -cne $D.Mine.Trim() -and ($D.Mine.Length -gt 30 -or $o.Val.Length -gt 30)) {
            $wd = Get-WordDiff $D.Mine $o.Val
            if ($wd -ne '') { [void]$Sb.Append('    ' + (& $Pad '[차이]') + $wd + "`r`n") }
        }
    }
}

# 모드 폴더에 넣는 비교 파일 (다른 번역 모드 제작자가 보고 가져가기 쉽게): 설정 12가 켜져 있을 때만, 꺼져 있으면 지움
function Write-CompareFile($Dupes) {
    $supp = Join-Path (Get-WorkDir) $SuppName
    if (-not (Test-Path -LiteralPath $supp -PathType Container)) { return }
    $fp = Join-Path $supp $CompareFileName
    $oldFp = Join-Path $supp $OldCompareFileName
    if (Test-Path -LiteralPath $oldFp) { Remove-Item -LiteralPath $oldFp -Force -ErrorAction SilentlyContinue }
    if (-not (Test-TargetOpt '비교파일' $null)) {
        if (Test-Path -LiteralPath $fp) { Remove-Item -LiteralPath $fp -Force -ErrorAction SilentlyContinue }
        return
    }
    # 다른 번역(번역 모드, 모드 자체 번역, 공식 번역) 중 하나라도 번역이 다른 키 (키마다 모든 출처를 보여 줌)
    $diff = @($Dupes | Where-Object { -not $_.Same } | Sort-Object Mod, FullKey)
    $srcs = @($diff | ForEach-Object { (Get-OthPairs $_) | ForEach-Object { $_.Src } } | Select-Object -Unique)
    $othersV = (@($srcs | Where-Object { $script:OthVer.ContainsKey($_) } | Sort-Object | ForEach-Object { "$_ $($script:OthVer[$_])" })) -join ', '
    $title = $SuppTitle
    $lblMine = "[$TargetLabel]"
    $lw = Get-DispWidth $lblMine
    foreach ($x in $srcs) { $w = Get-DispWidth "[$x]"; if ($w -gt $lw) { $lw = $w } }
    $pad = { param([string]$L) $L + (' ' * ($lw - (Get-DispWidth $L) + 2)) }
    # 버전: 작업 대상은 info.json, 각 모드는 번역 파일 이름(모드_버전.cfg)에서
    $suppVer = ''
    try { $iv = ((Read-TextUtf8 (Join-Path $supp 'info.json')) | ConvertFrom-Json).version; if ($iv) { $suppVer = " $iv" } } catch { }
    $koDir = Join-Path $supp 'locale\ko'
    $modVer = @{}
    foreach ($mn in @($diff | ForEach-Object { $_.Mod } | Select-Object -Unique)) {
        $vf = Find-SuppCfg $koDir $mn
        if ($vf) { $bn = [IO.Path]::GetFileNameWithoutExtension($vf); if ($bn.Length -gt $mn.Length) { $modVer[$mn] = $bn.Substring($mn.Length + 1) } }
    }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("${title}${suppVer}과(와) 다른 번역에서 번역이 다른 키 ($(Get-Date -Format 'yyyy-MM-dd'))`r`n`r`n")
    [void]$sb.Append("${TargetLabel}에 있는 번역 중, 다른 번역 모드나 모드 자체 번역, 공식 번역에도 있지만 번역이 다른 키 목록입니다. ($($diff.Count)개)`r`n")
    if ($othersV) { [void]$sb.Append("비교한 번역 모드: ${othersV}`r`n") }
    [void]$sb.Append("번역이 같은 키는 빼고, 다른 키만 모드별로 보여 줍니다. 키마다 그 키가 있는 모든 번역을 보여 줍니다.`r`n")
    [void]$sb.Append("[차이] 줄은 거의 같은 문장에서 달라진 단어입니다.`r`n")
    [void]$sb.Append("번역 끝의 `"(○○ 파일)`"은 이 키가 원래 속한 모드가 아닌 다른 모드용 파일에 든 번역입니다.`r`n")
    [void]$sb.Append("팩토리오는 파일 이름과 상관없이 키가 같으면 적용하므로, 그 모드가 없어도 이 키의 문구가 바뀝니다.`r`n")
    [void]$sb.Append("모드 이름 옆의 버전은 ${TargetLabel}이(가) 번역한 그 모드의 버전입니다.`r`n")
    if ($diff.Count -eq 0) { [void]$sb.Append("`r`n번역이 다른 키가 없습니다.`r`n") }
    $dm = ''
    foreach ($d in $diff) {
        if ($d.Mod -ne $dm) {
            $dm = $d.Mod
            $cnt = @($diff | Where-Object { $_.Mod -eq $dm }).Count
            $mv = ''; if ($modVer.ContainsKey($dm)) { $mv = " $($modVer[$dm])" }
            [void]$sb.Append("`r`n── $dm$mv ── ${cnt}개`r`n")
        }
        [void]$sb.Append("`r`n▶ $($d.FullKey)`r`n")
        if ($d.En) { [void]$sb.Append('    ' + (& $pad '[원문]') + $d.En + "`r`n") }
        [void]$sb.Append('    ' + (& $pad $lblMine) + $d.Mine + "`r`n")
        Add-OthLines $sb $d $pad $null $true
    }
    try { Write-TextUtf8 $fp $sb.ToString() } catch { Write-Host "  [경고] $CompareFileName 을(를) 쓰지 못했습니다: $($_.Exception.Message)" -ForegroundColor Yellow }
}

# 겹치는 번역 확인.txt를 쓰고 요약.txt에 넣을 부분을 돌려줌 (각 항목: Mod, FullKey, Mine, Other, Src, Same, IsNew)
function Write-DupReport($Dupes, [string]$Dir) {
    $dupes = $Dupes
    $su = New-Object System.Text.StringBuilder
    $fp = Join-Path $Dir '겹치는 번역 확인.txt'
    if ($dupes.Count -eq 0) {
        Write-TextUtf8 $fp "다른 번역 모드와 겹치는 번역 ($(Get-Date -Format 'yyyy-MM-dd HH:mm'))`r`n`r`n겹치는 번역이 없습니다.`r`n"
        Write-CompareFile $dupes
        [void]$su.Append("`r`n[다른 번역 모드와 겹치는 번역] 없음`r`n")
        return $su.ToString()
    }
    $dupNew = @($dupes | Where-Object { $_.IsNew }).Count
    $mineLbl = $TargetLabel
    $ask = '새로 겹치거나 바뀐 키가 없어서 병합할 때 묻지 않습니다.'
    if ($dupNew -gt 0) { $ask = '병합할 때 정리할지 묻습니다.' }
    $seeLine = "${SuppTitle}이(가) 나중에 적용되어 게임에는 ${mineLbl}의 번역이 보입니다. $ask`r`n"
    if ($IsCustom) { $seeLine = "게임에는 나중에 불러오는 모드의 번역이 보입니다. $ask`r`n" }
    $dS = @($dupes | Where-Object { $_.Same }).Count; $dD = $dupes.Count - $dS
    $hdr = "${SuppTitle}의 번역 중 다른 번역 모드에도 있는 키: 새로 겹치거나 바뀐 키 ${dupNew}개 (전체: 같음 ${dS}개 / 다름 ${dD}개)`r`n" + $seeLine
    $sorted = @($dupes | Sort-Object Mod, FullKey)
    [void]$su.Append("`r`n[다른 번역 모드와 겹치는 번역] ").Append($hdr)
    [void]$su.Append("전체 목록은 `"겹치는 번역 확인.txt`"에 있고, 여기에는 새로 겹치거나 번역이 바뀐 키만 보여 줍니다.`r`n")
    # 요약.txt: 모드별 개수 + 새 키
    $dm = ''
    foreach ($d in $sorted) {
        if ($d.Mod -ne $dm) {
            $dm = $d.Mod
            $dsA = 0; $dsB = 0; $dsN = 0
            foreach ($x in $dupes) { if ($x.Mod -eq $dm) { if ($x.Same) { $dsA++ } else { $dsB++ }; if ($x.IsNew) { $dsN++ } } }
            $line = "  ${dm}: 같음 ${dsA}개 / 다름 ${dsB}개"
            if ($dsN -gt 0) { $line += " - 새로 나온 것 ${dsN}개" }
            [void]$su.Append($line).Append("`r`n")
        }
        if ($d.Same -or -not $d.IsNew) { continue }
        [void]$su.Append("    $($d.FullKey)`r`n      ${mineLbl}: $($d.Mine)`r`n")
        foreach ($o in (Get-OthPairs $d)) {
            $note = ''; if ($o.File -and $o.File -ne $d.Mod) { $note = " ($($o.File) 파일)"; if ($o.Inst -eq '0') { $note = " ($($o.File) 파일, 설치 안 됨)" } }
            [void]$su.Append("      $($o.Src): $($o.Val)$note`r`n")
        }
    }

    # 겹치는 번역 확인.txt
    $bar = '=' * 60
    $df = New-Object System.Text.StringBuilder
    [void]$df.Append("다른 번역 모드와 겹치는 번역 ($(Get-Date -Format 'yyyy-MM-dd HH:mm'))`r`n`r`n")
    [void]$df.Append("■ 요약`r`n")
    [void]$df.Append("  작업 대상: ${mineLbl}`r`n")
    [void]$df.Append("  새로 겹치거나 바뀐 키: ${dupNew}개  (전체: 같음 ${dS}개 / 다름 ${dD}개)`r`n")
    [void]$df.Append("  $seeLine")
    [void]$df.Append("  번역이 같은 키는 개수만 셉니다. 병합에서 답한 키는 [확인한 키]로 넘어갑니다.`r`n")
    [void]$df.Append("  번역 끝의 `"(○○ 파일)`"은 다른 모드용 파일에 든 번역이라는 뜻입니다. 파일 이름과 상관없이 게임에 적용됩니다.`r`n")
    [void]$df.Append("  `"설치 안 됨`"이 붙은 번역은 설치하지 않은 모드용인데도 게임 문구를 바꾸는 번역이라, 내 번역을 지우면 그 번역이 보입니다.`r`n`r`n")
    [void]$df.Append("■ 다른 번역으로 바꾸려면`r`n")
    [void]$df.Append("  1. 다른 번역을 쓸 키의 `"▶`" 줄을 지우고 저장합니다. (아래 두 섹션 모두 가능)`r`n")
    [void]$df.Append("     그 아래 [원문], [내 번역], 다른 번역([SimpleKoreanLocale], [모드 자체 번역] 등), [차이] 줄은 함께 지워도 되고 남겨도 됩니다.`r`n")
    [void]$df.Append("     `"▶`" 줄을 남기고 아래 줄만 지우면 바뀌지 않습니다.`r`n")
    [void]$df.Append("  2. 병합(2)에서 5(파일에서 지운 키만 다른 번역 쓰기, 나머지는 내 번역)를 고릅니다.`r`n")
    [void]$df.Append("  지운 키는 내 번역에서 빠지고, 게임에는 다른 번역이 보입니다. 남은 키는 내 번역 그대로입니다.`r`n")
    [void]$df.Append("  ※ 실수로 지운 키 줄도 적용되니, 5 옆에 나오는 개수를 확인하세요.`r`n")
    [void]$df.Append("  ※ 다시 추출하면 이 파일은 새로 만들어집니다.`r`n")
    # 라벨 폭 맞추기
    $lblMine = '[내 번역]'; $lblDiff = '[차이]'; $lblEn = '[원문]'
    $lw = (Get-DispWidth $lblMine)
    foreach ($d in $dupes) { foreach ($o in (Get-OthPairs $d)) { $w = Get-DispWidth "[$($o.Src)]"; if ($w -gt $lw) { $lw = $w } } }
    $pad = { param([string]$L) $L + (' ' * ($lw - (Get-DispWidth $L) + 2)) }
    foreach ($part in @($true, $false)) {
        [void]$df.Append("`r`n$bar`r`n")
        if ($part) { [void]$df.Append("[새로 겹치거나 번역이 바뀐 키]`r`n") }
        else { [void]$df.Append("[확인한 키]  이미 답한 키입니다. 번역할 게 없을 때 병합(2)을 고르면 다시 정리할 수 있습니다.`r`n") }
        [void]$df.Append("$bar`r`n")
        $any = $false; $dm = ''; $sameOnly = New-Object System.Collections.Generic.List[string]
        $mods = @($sorted | Where-Object { $_.IsNew -eq $part } | ForEach-Object { $_.Mod } | Select-Object -Unique)
        foreach ($dm in $mods) {
            $items = @($sorted | Where-Object { $_.IsNew -eq $part -and $_.Mod -eq $dm })
            $any = $true
            $nS = @($items | Where-Object { $_.Same }).Count; $nD = $items.Count - $nS
            if ($nD -eq 0) { $sameOnly.Add("$dm ${nS}개"); continue }
            $mh = "`r`n── $dm ── 다름 ${nD}개"
            if ($nS -gt 0) { $mh += " / 같음 ${nS}개" }
            [void]$df.Append("$mh`r`n")
            foreach ($d in $items) {
                if ($d.Same) { continue }
                [void]$df.Append("`r`n▶ $($d.FullKey)`r`n")
                if ($d.En) { [void]$df.Append('    ' + (& $pad $lblEn) + $d.En + "`r`n") }
                [void]$df.Append('    ' + (& $pad $lblMine) + $d.Mine + "`r`n")
                Add-OthLines $df $d $pad
            }
        }
        if ($sameOnly.Count -gt 0) { [void]$df.Append("`r`n(번역이 같은 키만 있는 모드: $($sameOnly -join ', '))`r`n") }
        if (-not $any) { [void]$df.Append("`r`n없음`r`n") }
    }
    Write-TextUtf8 $fp $df.ToString()
    Write-CompareFile $dupes
    return $su.ToString()
}

# untranslated 폴더에서 직접 번역한 줄 수 (사전으로 미리 채운 줄, 영어 그대로인 줄은 세지 않음)
function Get-PendingTranslated([string]$Dir) {
    $metaPath = Join-Path $Dir '.병합정보.txt'
    if (-not (Test-Path -LiteralPath $metaPath)) { return 0 }
    $n = 0
    try {
        $isCsv = $false
        $files = New-Object System.Collections.Generic.List[object]
        $en = @{}
        $filled = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($line in [IO.File]::ReadAllLines($metaPath, [Text.Encoding]::UTF8)) {
            $p = $line.Split([char[]]@($US), 5)
            if ($p[0] -ceq 'F' -and $p.Count -ge 3) { $files.Add([pscustomobject]@{ File = $p[1]; Mod = $p[2] }) }
            elseif ($p[0] -ceq 'O' -and $p.Count -ge 2 -and $p[1] -eq 'csv') { $isCsv = $true }
            elseif ($p[0] -ceq 'S' -and $p.Count -ge 3) { [void]$filled.Add($p[1] + $US + $p[2]) }
            elseif ($p[0] -ceq 'K' -and $p.Count -ge 5) { $en[$p[1] + $US + $p[3]] = $p[4] }
        }
        foreach ($fm in $files) {
            $path = Join-Path $Dir $fm.File
            if (-not (Test-Path -LiteralPath $path)) { continue }
            if ($isCsv -or $fm.File -like '*.csv') { $entries = Read-CsvTranslations $path } else { $entries = Parse-Cfg (Read-TextAuto $path) }
            foreach ($e in $entries) {
                $k = $fm.Mod + $US + $e.FullKey
                if (-not $en.ContainsKey($k) -or $filled.Contains($k)) { continue }
                if ($e.Value.Trim().Length -eq 0 -or $e.Value -ceq $en[$k]) { continue }
                $n++
            }
        }
    } catch { return 0 }
    return $n
}

# 폴더 안에서 다른 프로그램이 열고 있는 파일 (엑셀은 연 csv를 잠가서 폴더를 옮길 수 없음)
function Get-LockedFiles([string]$Dir) {
    $out = New-Object System.Collections.Generic.List[string]
    if (-not (Test-Path -LiteralPath $Dir)) { return ,$out }
    foreach ($f in (Get-ChildItem -LiteralPath $Dir -Recurse -File -Force)) {
        try { $fs = [IO.File]::Open($f.FullName, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None); $fs.Dispose() }
        catch { $out.Add($f.Name) }
    }
    return ,$out
}

function Invoke-Extract([string]$Arg) {
    # 병합하지 않은 번역이 있으면 먼저 묻기 (추출하면 untranslated 폴더가 보관으로 옮겨짐)
    $untr = Join-Path $ToolDir 'untranslated'
    $pend = Get-PendingTranslated $untr
    if ($pend -gt 0) {
        Write-Host "untranslated 폴더에 아직 병합하지 않은 번역이 있습니다. (직접 번역한 줄 ${pend}개)" -ForegroundColor Yellow
        Write-Opt '  1  먼저 병합하고 추출'
        Write-Opt '  2  병합하지 않고 추출 (지금 폴더는 보관\이전 추출 결과로 옮겨짐)'
        Write-Opt '  3  취소'
        $pa = ([string](Read-Wait '번호를 고르세요 (Enter: 1)')).Trim()
        Write-Host ''
        if ($pa -eq '3' -or ($pa -ne '' -and $pa -ne '1' -and $pa -ne '2')) { Write-Host '취소했습니다.'; return }
        if ($pa -ne '2') {
            $script:Merged = $false
            Invoke-Merge $untr
            if (-not $script:Merged) { Write-Host ''; Write-Host '병합하지 않아서 추출도 하지 않았습니다.' -ForegroundColor Yellow; return }
            Write-Host ''
            Write-Host '이어서 추출합니다.' -ForegroundColor Cyan
        }
    }
    # 번역 파일 형식을 한 번도 고른 적 없으면 처음 한 번 묻기 (예전에 저장된 값이 있으면 그것이 기본)
    $fset = Load-Settings
    if ($fset['형식선택'] -ne 'Y') {
        $cur = 'csv'
        $sp = Join-Path $ToolDir '.데이터\설정.txt'
        if (Test-Path -LiteralPath $sp) {
            foreach ($line in [IO.File]::ReadAllLines($sp, [Text.Encoding]::UTF8)) { if ($line -match '^형식=(cfg|csv)\s*$') { $cur = $Matches[1] } }
        }
        $defNo = '1'; if ($cur -eq 'cfg') { $defNo = '2' }
        Write-Host '번역할 파일 형식을 고르세요. (나중에 6(설정) → 2(추출 형식)에서 바꿀 수 있습니다)'
        Write-Opt '  1  csv (엑셀 등으로 번역)'
        Write-Opt '  2  cfg (메모장으로 번역)'
        $fa = ([string](Read-Wait "번호를 고르세요 (Enter: $defNo)")).Trim()
        if ($fa -eq '') { $fa = $defNo }
        if ($fa -eq '2') { $fset['형식'] = 'cfg' } else { $fset['형식'] = 'csv' }
        $fset['형식선택'] = 'Y'
        Save-Settings $fset
        Write-Host ''
    }
    # 이전 결과(untranslated 폴더)는 추출이 끝날 때 보관으로 옮기므로, 열려 있는 파일이 있으면 모드를 읽기 전에 알림
    $locked = Get-LockedFiles $untr
    if ($locked.Count -gt 0) {
        Write-Host "untranslated 폴더의 파일이 다른 프로그램(엑셀 등)에 열려 있어서 추출할 수 없습니다." -ForegroundColor Yellow
        foreach ($lf in ($locked | Select-Object -First 10)) { Write-Host "  $lf" -ForegroundColor Yellow }
        if ($locked.Count -gt 10) { Write-Host "  ... 외 $($locked.Count - 10)개" -ForegroundColor Yellow }
        Write-Host '그 파일을 닫은 뒤 다시 실행하세요.'
        return
    }
    $opt = Get-ExtractOptions
    $target = Get-DroppedMod $Arg
    if ($target -ne $null) {
        # 모드 하나만 추출: 모드가 들어 있는 폴더가 mods 폴더면 그곳을, 아니면 기본 mods 폴더를 사용
        $parent = Split-Path -Parent $target.Path
        if (Test-Path -LiteralPath (Join-Path $parent 'mod-list.json')) { $modsDir = $parent } else { $modsDir = Resolve-ModsDir '' }
    } else {
        $modsDir = Resolve-ModsDir $Arg
    }
    Write-Host "mods 폴더: $modsDir"

    $modList = (Read-TextUtf8 (Join-Path $modsDir 'mod-list.json')) | ConvertFrom-Json
    $enabled = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($m in $modList.mods) { if ($m.enabled) { [void]$enabled.Add([string]$m.name) } }
    foreach ($on in $OverlayNames) { [void]$enabled.Add($on) }

    Write-Host '모드 파일 확인 중...'
    $all = Get-ModSources $modsDir
    $allMods = ($opt.AllMods -and $target -eq $null)
    if ($allMods) { foreach ($n in @($all.Keys)) { [void]$enabled.Add($n) } }
    # 한글화 보충, 개인용 번역, 작업 대상인 직접 만든 번역 모드는 "작업 중인 모드"를 먼저 씀 (mods의 zip보다 최신)
    foreach ($on in $OverlayNames) {
        $wp = Join-Path (Join-Path $ToolDir '작업 중인 모드') $on
        if (Test-Path -LiteralPath (Join-Path $wp 'info.json')) {
            $wm = Read-DirMod $wp
            if ($wm -ne $null) { $all[$on] = $wm }
        }
    }
    $targetOff = $false
    if ($target -ne $null) {
        if ($OverlayNames -contains $target.Name) { throw '한글화 보충, 개인용 번역, 작업 대상인 번역 모드는 추출 대상으로 고를 수 없습니다.' }
        $targetOff = -not $enabled.Contains($target.Name)
        $all[$target.Name] = $target
        [void]$enabled.Add($target.Name)
        $state = ''; if ($targetOff) { $state = ' (모드 목록에서 비활성화됨)' }
        Write-Host "대상 모드: $($target.Name) $($target.Version)$state" -ForegroundColor Cyan
    }
    $sortedActive = @($all.Values | Where-Object { $enabled.Contains($_.Name) } | Sort-Object Name)

    # 기본 게임(base, Space Age 등)의 원문과 공식 번역: 다른 모드가 기본 게임 문구를 바꾼 키를 찾는 데 사용
    $official = New-Object System.Collections.Generic.List[object]
    $gameData = Find-DataDir
    if ($gameData) {
        foreach ($on in @('core', 'base', 'elevated-rails', 'quality', 'recycler', 'space-age')) {
            $use = ($allMods -or $on -eq 'core' -or $on -eq 'base' -or $enabled.Contains($on))
            if ($on -eq 'recycler' -and ($enabled.Contains('quality') -or $enabled.Contains('space-age'))) { $use = $true }
            if (-not $use) { continue }
            $op = Join-Path $gameData $on
            if (-not (Test-Path -LiteralPath (Join-Path $op 'locale'))) { continue }
            try {
                $om = Read-DirMod $op
                if ($om -eq $null) { $om = [pscustomobject]@{ Name = $on; Version = ''; Path = $op; IsZip = $false; Prefix = ''; Title = $on; Description = ''; Deps = @(); IsOfficial = $true } }
                $om.IsOfficial = $true
                $official.Add($om)
                $all[$om.Name] = $om
                [void]$enabled.Add($om.Name)
            } catch { }
        }
        Write-Host "기본 게임 원문: $gameData"
    } else {
        Write-Host '  [경고] 팩토리오 설치 폴더를 찾지 못해 기본 게임 문구를 바꾸는 키는 확인하지 않습니다.' -ForegroundColor Yellow
    }

    # 기본 게임을 먼저, 보충 모드는 마지막에 읽어서 다른 번역보다 우선하게 함
    $active = New-Object System.Collections.Generic.List[object]
    foreach ($x in $official) { $active.Add($x) }
    foreach ($x in $sortedActive) { if ($OverlayNames -notcontains $x.Name) { $active.Add($x) } }
    foreach ($on in $OverlayNames) { foreach ($x in $sortedActive) { if ($x.Name -eq $on) { $active.Add($x) } } }
    if ($target -ne $null) { Write-Host "모드 $($active.Count)개의 번역을 읽고, $($target.Name)만 추출합니다." }
    elseif ($allMods) { Write-Host "mods 폴더의 모드 $($active.Count)개를 검사합니다. (비활성화된 모드 포함)" }
    else { Write-Host "활성화된 모드 $($active.Count)개를 검사합니다." }

    $enByMod = New-Object System.Collections.Generic.List[object]
    $koAll = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    $enAll = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $koAttr = @{}
    $transOnly = New-Object System.Collections.Generic.List[string]
    $enSrc = New-Object 'System.Collections.Generic.Dictionary[string,object]'   # 키 -> 그 키를 가진 모드들의 영어 원문
    $condVal = New-Object 'System.Collections.Generic.Dictionary[string,string]' # "모드␟키" -> 보충 모드의 조건부 번역
    $koSrc = New-Object 'System.Collections.Generic.Dictionary[string,string]'   # "모드␟키" -> 그 번역이 든 모드들 (쉼표로)
    $koFrom = New-Object 'System.Collections.Generic.Dictionary[string,string]'  # 키 -> 지금 적용되는 번역이 든 모드 (마지막에 읽은 것)
    # 포크 모드 번역 확인용
    $koFor = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)   # "파일 대상 모드␟키"
    $koOvl = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)   # 보충 모드에 든 키
    $koFrgn = New-Object 'System.Collections.Generic.Dictionary[string,string]'                # 키 -> 설치되지 않은 모드용 번역의 출처
    $othKo = New-Object 'System.Collections.Generic.Dictionary[string,object]'                 # 키 -> 다른 번역들 (Src: 번역 모드 이름 또는 모드 자체 번역, Val)
    # 겹치는 번역은 작업 대상(한글화 보충, 개인용 번역 등)에 든 키만 비교하므로 그 키만 모음 (겹치는 번역 확인이 꺼져 있으면 비어 있음)
    $othWant = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $wKo = Join-Path (Join-Path (Get-WorkDir) $SuppName) 'locale\ko'
    if ((Test-TargetOpt '겹침' $null) -and (Test-Path -LiteralPath $wKo)) {
        foreach ($wf in (Get-ChildItem -LiteralPath $wKo -Filter '*.cfg' -File)) {
            if ($wf.BaseName.StartsWith('_')) { continue }
            foreach ($e in (Parse-Cfg (Read-TextUtf8 $wf.FullName))) { [void]$othWant.Add($e.FullKey) }
        }
    }

    $i = 0
    foreach ($mod in $active) {
        $i++
        Write-Host ("  ({0}/{1}) {2}" -f $i, $active.Count, $mod.Name)
        try {
            $enFiles = Get-LocaleFiles $mod 'en'
            $koFiles = Get-LocaleFiles $mod 'ko'
        } catch {
            Write-Host "    [경고] 번역 파일 읽기 실패: $($_.Exception.Message)" -ForegroundColor Yellow
            continue
        }

        # 보충 모드의 영어 파일(조건부 번역의 원문)은 원본 문구가 아니므로 읽지 않음
        if ($OverlayNames -contains $mod.Name) { $enFiles = New-Object System.Collections.Generic.List[object] }

        if ($enFiles.Count -gt 0) {
            $entries = New-Object System.Collections.Generic.List[object]
            $byKey = New-Object 'System.Collections.Generic.Dictionary[string,object]'
            foreach ($f in $enFiles) {
                foreach ($e in (Parse-Cfg $f.Text)) {
                    if ($byKey.ContainsKey($e.FullKey)) { $byKey[$e.FullKey].Value = $e.Value }
                    else { $byKey[$e.FullKey] = $e; $entries.Add($e); [void]$enAll.Add($e.FullKey) }
                }
            }
            foreach ($e in $entries) {
                if (-not $enSrc.ContainsKey($e.FullKey)) { $enSrc[$e.FullKey] = New-Object System.Collections.Generic.List[object] }
                $enSrc[$e.FullKey].Add([pscustomobject]@{ Mod = $mod.Name; Value = $e.Value })
            }
            if (-not $mod.IsOfficial -and ($target -eq $null -or $mod.Name -eq $target.Name)) {
                $enByMod.Add([pscustomobject]@{ Mod = $mod; Entries = $entries })
            }
        }

        # 보충 모드의 조건부 번역 (키: 모드:섹션:이름)
        if ($OverlayNames -contains $mod.Name) {
            $keep = New-Object System.Collections.Generic.List[object]
            foreach ($f in $koFiles) {
                if ($f.File -ne '_conditional') { $keep.Add($f); continue }
                foreach ($e in (Parse-Cfg $f.Text)) {
                    $cp = $e.Key.Split(':')
                    if ($cp.Count -ge 3) { $condVal[$cp[0] + $US + $cp[1] + '.' + ($cp[2..($cp.Count - 1)] -join ':')] = $e.Value }
                }
            }
            $koFiles = $keep
        }

        # 다른 모드 이름의 번역 파일을 가진 모드 = 번역 제공 모드 (예: 심플한 한글 번역)
        $targets = New-Object System.Collections.Generic.List[object]
        $isProvider = $false
        # 같은 이름의 영어 파일이 있는 한국어 파일은 그 모드 자체 번역 (예: cybersyn의 en/base.cfg와 ko/base.cfg)
        $enNames = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($f in $enFiles) { [void]$enNames.Add([string]$f.File) }
        foreach ($f in $koFiles) {
            if ($enNames.Contains([string]$f.File)) { $targets.Add($mod.Name); continue }
            $t = Get-ModFromFile $f.File $all
            $targets.Add($t)
            if ($t -ne $null -and $t -ne $mod.Name) { $isProvider = $true }
        }
        if ($koFiles.Count -gt 0 -and $enFiles.Count -eq 0) { $isProvider = $true }
        if ($isProvider -and $OverlayNames -notcontains $mod.Name) { $transOnly.Add($mod.Name) }

        for ($fi = 0; $fi -lt $koFiles.Count; $fi++) {
            $f = $koFiles[$fi]
            $t = $targets[$fi]
            $attr = $null
            if ($t -ne $null) {
                if ($enabled.Contains($t)) { $attr = $t }
            } elseif (-not $isProvider -and $enFiles.Count -gt 0) {
                $attr = $mod.Name
            }
            if ($attr -ne $null -and -not $koAttr.ContainsKey($attr)) {
                $koAttr[$attr] = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            }
            $srcLabel = Get-SrcLabel $mod.Name
            # 이 파일이 어느 모드용인지 (설치되지 않은 모드용이면 파일 이름에서)
            $fileFor = $t
            if ($fileFor -eq $null) { if ($isProvider) { $fileFor = Get-CfgMod $f.File } else { $fileFor = $mod.Name } }
            $isOvl = ($OverlayNames -contains $mod.Name)
            $frgnTag = $null
            if (-not $isOvl -and -not $enabled.Contains($fileFor)) { $frgnTag = "${fileFor}용, $($mod.Name)" }
            $forPrefix = $fileFor + $US
            # 작업 대상과 비교할 다른 번역 (겹치는 번역 확인용): 다른 번역 모드, 모드 자체 번역, 작업 대상이 개인용 번역이면 한글화 보충
            $othLbl = $null
            if ($mod.Name -eq $SuppName) { }
            elseif ($isOvl) { if ($mod.Name -eq $MainName) { $othLbl = '한글화 보충' } }
            elseif ($isProvider) { $othLbl = $mod.Name }
            elseif ($fileFor -eq $mod.Name) { if ($mod.IsOfficial) { $othLbl = '공식 번역' } else { $othLbl = '모드 자체 번역' } }
            if ($othLbl -ne $null -and $othWant.Count -eq 0) { $othLbl = $null }
            $othInst = '1'; if (-not $enabled.Contains($fileFor)) { $othInst = '0' }
            if ($othLbl -ne $null -and $othLbl -ne '모드 자체 번역' -and $othLbl -ne '공식 번역' -and $mod.Version) { $script:OthVer[$othLbl] = [string]$mod.Version }
            foreach ($e in (Parse-Cfg $f.Text)) {
                # 게임에는 파일 이름과 상관없이 키마다 번역 하나가 적용되므로 키만으로 비교
                if ($othLbl -ne $null -and $othWant.Contains($e.FullKey)) {
                    $ol = $null
                    if (-not $othKo.TryGetValue($e.FullKey, [ref]$ol)) { $ol = [System.Collections.Generic.List[object]]::new(); $othKo[$e.FullKey] = $ol }
                    $hit = $null
                    foreach ($x in $ol) { if ($x.Src -eq $othLbl) { $hit = $x } }
                    if ($hit -ne $null) { $hit.Val = $e.Value; $hit.File = $fileFor; $hit.Inst = $othInst } else { $ol.Add([pscustomobject]@{ Src = $othLbl; Val = $e.Value; File = $fileFor; Inst = $othInst }) }
                }
                if ($isOvl) { [void]$koOvl.Add($e.FullKey) } else { [void]$koFor.Add($forPrefix + $e.FullKey) }
                if ($frgnTag -ne $null) {
                    $prevTag = $null
                    if (-not $koFrgn.TryGetValue($e.FullKey, [ref]$prevTag)) { $koFrgn[$e.FullKey] = $frgnTag }
                    elseif ($prevTag.IndexOf($frgnTag) -lt 0) { $koFrgn[$e.FullKey] = $prevTag + ' / ' + $frgnTag }
                }
                $koAll[$e.FullKey] = $e.Value
                $koFrom[$e.FullKey] = $mod.Name
                if ($attr -ne $null) {
                    [void]$koAttr[$attr].Add($e.FullKey)
                    $sk = $attr + $US + $e.FullKey
                    $prevSrc = $null
                    if (-not $koSrc.TryGetValue($sk, [ref]$prevSrc)) { $koSrc[$sk] = $srcLabel }
                    elseif ((', ' + $prevSrc + ', ').IndexOf(', ' + $srcLabel + ', ') -lt 0) { $koSrc[$sk] = $prevSrc + ', ' + $srcLabel }
                }
            }
        }
    }

    # 모드 이름/설명: 영어 파일에 없으면 info.json의 제목과 설명을 원문으로 사용
    $transSet = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($t in $transOnly) { [void]$transSet.Add($t) }
    $emByName = @{}
    foreach ($em in $enByMod) { $emByName[$em.Mod.Name] = $em }
    foreach ($mod in $active) {
        if (-not $opt.ModNames) { break }
        if ($OverlayNames -contains $mod.Name -or $transSet.Contains($mod.Name) -or $mod.IsOfficial) { continue }
        if ($target -ne $null -and $mod.Name -ne $target.Name) { continue }
        $em = $null
        if ($emByName.ContainsKey($mod.Name)) { $em = $emByName[$mod.Name] }
        $have = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        if ($em -ne $null) { foreach ($e in $em.Entries) { [void]$have.Add($e.FullKey) } }
        $extra = New-Object System.Collections.Generic.List[object]
        $title = $mod.Title
        if (-not $title) { $title = $mod.Name }
        $fkN = "mod-name.$($mod.Name)"
        if (-not $have.Contains($fkN)) {
            $extra.Add([pscustomobject]@{ Section = 'mod-name'; Key = $mod.Name; Value = $title.Trim(); FullKey = $fkN })
        }
        $desc = ([string]$mod.Description).Trim() -replace "`r`n", "`n" -replace "`r", "`n"
        $desc = $desc.Replace("`n", '\n')
        $fkD = "mod-description.$($mod.Name)"
        if ($desc -and -not $have.Contains($fkD)) {
            $extra.Add([pscustomobject]@{ Section = 'mod-description'; Key = $mod.Name; Value = $desc; FullKey = $fkD })
        }
        if ($extra.Count -eq 0) { continue }
        if ($em -eq $null) {
            $em = [pscustomobject]@{ Mod = $mod; Entries = (New-Object System.Collections.Generic.List[object]) }
            $enByMod.Add($em); $emByName[$mod.Name] = $em
        }
        $em.Entries.InsertRange(0, $extra)
    }

    $dataDir = Join-Path $ToolDir '.데이터'
    $snapPath = Join-Path $dataDir '원문스냅샷.txt'
    $firstRun = -not (Test-Path -LiteralPath $snapPath)
    $snap = Load-Snapshot $snapPath
    # 원문을 기록할 때 적용되던 번역 (원문이 바뀌었을 때 번역도 함께 바뀌었는지 보는 데 사용)
    $koSnapPath = Join-Path $dataDir '번역스냅샷.txt'
    $koSnap = Load-Snapshot $koSnapPath
    $koUpdated = 0

    # 의존성과 원문 출처 정보 (Get-Overlap에서 사용)
    $script:depOf = @{}
    foreach ($dm in $all.Values) { $script:depOf[$dm.Name] = $dm }
    $script:closure = @{}
    $script:enSrc = $enSrc
    $script:protoOwners = @{}
    foreach ($kv in $enSrc.GetEnumerator()) {
        $pn = Get-ProtoName $kv.Key
        if ($pn -eq $null) { continue }
        if (-not $script:protoOwners.ContainsKey($pn)) { $script:protoOwners[$pn] = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase) }
        foreach ($x in $kv.Value) { [void]$script:protoOwners[$pn].Add($x.Mod) }
    }
    $depOf = $script:depOf

    # 결과 계산
    $exclPath = Join-Path $ToolDir '보관\번역제외.txt'
    if (-not (Test-Path -LiteralPath $exclPath)) {
        # 없으면 설명만 있는 빈 목록을 만듦
        $ed = Split-Path -Parent $exclPath
        if (-not (Test-Path -LiteralPath $ed)) { New-Item -ItemType Directory -Path $ed -Force | Out-Null }
        $et = "# 번역제외.txt - 영어 그대로 두는 것이 맞아서 추출하지 않을 키 목록`r`n" +
              "# 한 줄에 `"모드이름 섹션.키`" 형식으로 적습니다. (모드이름과 키 사이는 띄어쓰기)`r`n" +
              "# 모드이름과 키는 untranslated 폴더의 cfg 파일 맨 위 `"; 모드:`" 줄과 [섹션] 아래 키를 보고 적으세요.`r`n" +
              "# #이나 ;로 시작하는 줄은 주석입니다.`r`n"
        [IO.File]::WriteAllText($exclPath, $et, (New-Object System.Text.UTF8Encoding($true)))
    }
    $excl = Load-Exclusions $exclPath
    $exclAuto = 0; $exclManual = 0
    $tset = Load-Settings
    $condOn = Test-TargetOpt '조건부' $tset
    $dupOn = Test-TargetOpt '겹침' $tset
    $forkOn = Test-TargetOpt '포크' $tset
    $orphOn = Test-TargetOpt '삭제키' $tset
    $assigned = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $results = New-Object System.Collections.Generic.List[object]
    $borrowed = New-Object System.Collections.Generic.List[object]
    foreach ($em in $enByMod) {
        $name = $em.Mod.Name
        $old = $null
        if ($snap.ContainsKey($name)) { $old = $snap[$name] } else { $old = New-Object 'System.Collections.Generic.Dictionary[string,string]' }
        $new = New-Object 'System.Collections.Generic.Dictionary[string,string]'
        $kOld = $null
        if ($koSnap.ContainsKey($name)) { $kOld = $koSnap[$name] } else { $kOld = New-Object 'System.Collections.Generic.Dictionary[string,string]' }
        $kNew = New-Object 'System.Collections.Generic.Dictionary[string,string]'
        $items = New-Object System.Collections.Generic.List[object]
        foreach ($e in $em.Entries) {
            $fk = $e.FullKey
            $ov = Get-Overlap $name $fk $e.Value
            # 조건부 번역 설정이 꺼져 있으면 조건부 대상도 [주의](항상 적용)로
            if ($ov -ne $null -and $ov.Kind -eq 'P' -and -not $condOn) { $ov = [pscustomobject]@{ Kind = 'W'; From = $ov.From; CondOff = $true } }
            # 다른 출처의 문구를 바꾸는 키는, 이 모드용 번역(조건부 번역 또는 이 모드 이름의 번역 파일)이 있어야 번역된 것으로 봄
            $cur = $null; $has = $false; $aKey = $fk
            if ($ov -ne $null) {
                $aKey = $name + $US + $fk
                if ($condVal.ContainsKey($aKey)) { $has = $true; $cur = $condVal[$aKey] }
                elseif ($koAttr.ContainsKey($name) -and $koAttr[$name].Contains($fk) -and $koAll.ContainsKey($fk)) { $has = $true; $cur = $koAll[$fk] }
            } elseif ($koAll.ContainsKey($fk)) { $has = $true; $cur = $koAll[$fk] }
            # 번역이 설치되지 않은 다른 모드용 파일에서만 오는 키 (예: 포크 모드가 원래 모드의 번역을 씀)
            if ($forkOn -and $has -and $ov -eq $null -and $koFrgn.ContainsKey($fk) -and -not $koOvl.Contains($fk) -and -not $koFor.Contains($name + $US + $fk)) {
                $borrowed.Add([pscustomobject]@{ Mod = $name; FullKey = $fk; En = $e.Value; Ko = $cur; From = $koFrgn[$fk] })
            }
            if (-not $has) {
                $new[$fk] = $e.Value
                if ($excl.Contains($name + $US + $fk)) { $exclManual++; continue }
                if (Test-NoText $e.Value) { $exclAuto++; continue }
                if ($assigned.Add($aKey)) { $items.Add([pscustomobject]@{ E = $e; Kind = 'N'; Old = $null; Ko = $null; Ov = $ov }) }
            } elseif ($old.ContainsKey($fk)) {
                $prev = $old[$fk]
                $new[$fk] = $prev
                $kPrev = $null
                $hasK = $kOld.TryGetValue($fk, [ref]$kPrev)
                $kNew[$fk] = $cur
                if ($prev -cne $e.Value) {
                    # 원문과 함께 번역도 바뀌었으면 새 원문에 맞춘 번역으로 봄 (예: 모드 제작자가 영어와 한국어를 같이 고침)
                    # 번역 기록이 없으면(1.5 이하에서 기록한 원문) 모드 자체 번역만 새 원문에 맞춘 것으로 봄
                    $koChanged = $false
                    if ($hasK) { $koChanged = ($kPrev -cne $cur) }
                    elseif ($ov -eq $null -and $koFrom.ContainsKey($fk) -and $koFrom[$fk] -eq $name) { $koChanged = $true }
                    if ($koChanged) { $koUpdated++; $new[$fk] = $e.Value; continue }
                    if ($hasK) { $kNew[$fk] = $kPrev }   # 번역이 그대로면 원문을 기록할 때의 번역을 계속 기준으로 씀
                    if ($excl.Contains($name + $US + $fk)) { $exclManual++; $new[$fk] = $e.Value; $kNew[$fk] = $cur; continue }
                    if (Test-NoText $e.Value) { $exclAuto++; $new[$fk] = $e.Value; $kNew[$fk] = $cur; continue }
                    if ($assigned.Add($aKey)) { $items.Add([pscustomobject]@{ E = $e; Kind = 'C'; Old = $prev; Ko = $cur; Ov = $ov }) }
                }
            } else {
                $new[$fk] = $e.Value
                $kNew[$fk] = $cur
            }
        }
        $snap[$name] = $new
        $koSnap[$name] = $kNew
        $results.Add([pscustomobject]@{ Mod = $em.Mod; Items = $items })
    }

    # 출력 폴더 준비 (이전 결과는 지우지 않고 옮겨 둠)
    $outDir = Join-Path $ToolDir 'untranslated'
    if (Test-Path -LiteralPath $outDir) {
        $prevDir = Join-Path $ToolDir '보관\이전 추출 결과'
        if (-not (Test-Path -LiteralPath $prevDir)) { New-Item -ItemType Directory -Path $prevDir -Force | Out-Null }
        $dest = Join-Path $prevDir ('untranslated_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
        try { Move-Item -LiteralPath $outDir -Destination $dest -ErrorAction Stop }
        catch { throw "이전 결과(untranslated 폴더)를 보관으로 옮기지 못했습니다. 그 폴더의 파일이 엑셀 등에 열려 있으면 닫은 뒤 다시 실행하세요.`n($($_.Exception.Message))" }
        Write-Host "이전 결과를 옮겨 두었습니다: $dest"
        Prune-Archive $prevDir '추출보관'
    }
    New-Item -ItemType Directory -Path $outDir | Out-Null

    $meta = New-Object System.Text.StringBuilder
    [void]$meta.Append('M').Append($US).Append($modsDir).Append("`r`n")
    foreach ($t in $transOnly) { [void]$meta.Append('T').Append($US).Append($t).Append("`r`n") }
    $hasGloss = $opt.Glossary -ne $null
    if ($opt.Format -eq 'csv') { [void]$meta.Append('O').Append($US).Append('csv').Append("`r`n") }

    $totalN = 0; $totalC = 0; $doneCount = 0; $totalP = 0; $totalW = 0; $totalF = 0
    $summaryRows = New-Object System.Collections.Generic.List[string]
    foreach ($r in $results) {
        $items = $r.Items
        if ($items.Count -eq 0) { $doneCount++; continue }
        $name = $r.Mod.Name
        $n = @($items | Where-Object { $_.Kind -eq 'N' }).Count
        $c = $items.Count - $n
        $totalN += $n; $totalC += $c

        $order = New-Object System.Collections.Generic.List[string]
        $groups = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        foreach ($it in $items) {
            $s = $it.E.Section
            if (-not $groups.ContainsKey($s)) { $groups[$s] = New-Object System.Collections.Generic.List[object]; $order.Add($s) }
            $groups[$s].Add($it)
        }
        if ($order.Remove('')) { $order.Insert(0, '') }

        $sb = New-Object System.Text.StringBuilder
        $csvRows = New-Object System.Collections.Generic.List[object]
        [void]$sb.Append("; 모드: $name $($r.Mod.Version)`r`n")
        [void]$sb.Append("; 미번역 ${n}개 / 원문 변경 ${c}개`r`n")
        [void]$sb.Append("; 값(= 뒤)을 한국어로 바꾼 뒤 모드 번역 도우미.bat을 실행하세요. 영어 그대로 둔 줄은 병합되지 않습니다.`r`n")
        foreach ($s in $order) {
            [void]$sb.Append("`r`n")
            if ($s -ne '') { [void]$sb.Append("[$s]`r`n") }
            foreach ($it in $groups[$s]) {
                $marks = New-Object System.Collections.Generic.List[string]
                if ($it.Kind -eq 'C') { $marks.Add('원문 변경') }
                if ($it.Ov -ne $null) { if ($it.Ov.Kind -eq 'P') { $marks.Add('조건부') } else { $marks.Add('주의') } }
                $sug = Get-Suggestion $opt.Glossary $it.E.Value
                $filled = ($opt.Fill -and $sug -and $FillSections.Contains($it.E.Section))
                if ($filled) {
                    $marks.Add('사전 채움'); $totalF++
                    [void]$meta.Append('S').Append($US).Append($name).Append($US).Append($it.E.FullKey).Append("`r`n")
                }
                $outVal = $it.E.Value; if ($filled) { $outVal = $sug }
                $csvVal = ''; if ($filled) { $csvVal = $sug }
                if ($opt.Format -eq 'csv') {
                    # 열: 섹션, 키, 영어 원문, 번역, 사전 추천, 표시, 이전 원문, 기존 번역 (원문 변경은 이전 원문 열로 알 수 있어 표시에 넣지 않음)
                    $old = ''; $cur = ''
                    if ($it.Kind -eq 'C') { $old = [string]$it.Old; $cur = [string]$it.Ko }
                    $mk = @($marks | Where-Object { $_ -ne '원문 변경' }) -join ', '
                    $csvRows.Add(@($it.E.Section, $it.E.Key, $it.E.Value, $csvVal, [string]$sug, $mk, $old, $cur))
                }
                if ($it.Kind -eq 'C') {
                    [void]$sb.Append("; [원문 변경] 이전 원문: $($it.Old)`r`n")
                    [void]$sb.Append("; 기존 번역: $($it.Ko)`r`n")
                }
                if ($it.Ov -ne $null) {
                    if ($it.Ov.Kind -eq 'P') {
                        [void]$sb.Append("; [조건부] $($it.Ov.From)의 문구를 바꾸는 키입니다. 병합하면 ${name}이(가) 활성화되어 있을 때만 적용됩니다.`r`n")
                        $totalP++
                    } else {
                        if ($it.Ov.CondOff) { [void]$sb.Append("; [주의] $($it.Ov.From)의 문구를 바꾸는 키입니다. 조건부 번역 설정이 꺼져 있어서 ${name}이(가) 없어도 항상 적용됩니다.`r`n") }
                        else { [void]$sb.Append("; [주의] $($it.Ov.From)의 문구를 바꾸는 키입니다. 조건을 걸 수 없어서 ${name}이(가) 없어도 항상 적용됩니다.`r`n") }
                        $totalW++
                    }
                    [void]$meta.Append('X').Append($US).Append($name).Append($US).Append($it.E.FullKey).Append($US).Append($it.Ov.Kind).Append($US).Append($it.Ov.From).Append("`r`n")
                }
                if ($filled) { [void]$sb.Append("; [사전 채움] 원문: $($it.E.Value)`r`n") }
                elseif ($sug) { [void]$sb.Append("; [사전] $sug`r`n") }
                [void]$sb.Append($it.E.Key).Append('=').Append($outVal).Append("`r`n")
                [void]$meta.Append('K').Append($US).Append($name).Append($US).Append($it.Kind).Append($US).Append($it.E.FullKey).Append($US).Append($it.E.Value).Append("`r`n")
            }
        }
        $baseName = ($name -replace '[\\/:*?"<>|]', '_')
        if ($opt.Format -eq 'csv') {
            # 내용이 있는 열만 만듦 (섹션, 키, 영어 원문, 번역은 항상)
            $colNames = @('섹션', '키', '영어 원문', '번역', '사전 추천', '표시', '이전 원문', '기존 번역')
            $useCol = @($true, $true, $true, $true, $false, $false, $false, $false)
            foreach ($row in $csvRows) { for ($ci = 4; $ci -lt 8; $ci++) { if ($row[$ci]) { $useCol[$ci] = $true } } }
            $csv = New-Object System.Text.StringBuilder
            $hc = @(); for ($ci = 0; $ci -lt 8; $ci++) { if ($useCol[$ci]) { $hc += $colNames[$ci] } }
            [void]$csv.Append(($hc -join ',')).Append("`r`n")
            foreach ($row in $csvRows) {
                $fs = @(); for ($ci = 0; $ci -lt 8; $ci++) { if ($useCol[$ci]) { $fs += (Csv-Field ([string]$row[$ci])) } }
                [void]$csv.Append(($fs -join ',')).Append("`r`n")
            }
            # 엑셀에서 한글이 깨지지 않게 BOM을 붙여 저장
            $fileName = $baseName + '.csv'
            [IO.File]::WriteAllText((Join-Path $outDir $fileName), $csv.ToString(), (New-Object System.Text.UTF8Encoding($true)))
        } else {
            $fileName = $baseName + '.cfg'
            Write-TextUtf8 (Join-Path $outDir $fileName) $sb.ToString()
        }
        [void]$meta.Append('F').Append($US).Append($fileName).Append($US).Append($name).Append("`r`n")
        $summaryRows.Add(("  {0} : 미번역 {1} / 원문 변경 {2}" -f $name, $n, $c))
    }
    # 작업 중인 모드의 일반 번역 중, 다른 출처의 개체 문구를 바꾸는 키 (다음 병합 때 조건부로 옮김)
    $reclass = New-Object System.Collections.Generic.List[object]
    $rSupp = Join-Path (Get-WorkDir) $SuppName
    $rKo = Join-Path $rSupp 'locale\ko'
    if ($condOn -and (Test-Path -LiteralPath $rKo)) {
        $rCond = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($c in (Read-Cond $rSupp 'ko')) { [void]$rCond.Add($c.Mod + $US + $c.FullKey) }
        foreach ($f in (Get-ChildItem -LiteralPath $rKo -Filter '*.cfg' -File)) {
            if ($f.BaseName.StartsWith('_')) { continue }
            $m = Get-ModFromFile $f.BaseName $all
            if ($m -eq $null -or $m -eq 'core' -or $m -eq 'base') { continue }
            if ($target -ne $null -and $m -ne $target.Name) { continue }
            foreach ($e in (Parse-Cfg (Read-TextUtf8 $f.FullName))) {
                $fk = $e.FullKey
                if ($rCond.Contains($m + $US + $fk) -or -not $script:enSrc.ContainsKey($fk)) { continue }
                $en = $null
                foreach ($x in $script:enSrc[$fk]) { if ($x.Mod -eq $m) { $en = $x.Value } }
                if ($en -eq $null) { continue }
                $ov = Get-Overlap $m $fk $en
                if ($ov -eq $null -or $ov.Kind -ne 'P') { continue }
                $reclass.Add([pscustomobject]@{ Mod = $m; FullKey = $fk; En = $en; From = $ov.From })
                [void]$meta.Append('R').Append($US).Append($SuppName).Append($US).Append($m).Append($US).Append($fk).Append($US).Append($en).Append("`r`n")
            }
        }
    }
    # 작업 대상의 일반 번역 중 다른 번역 모드에도 있는 키 (작업 대상이 나중에 적용되어 작업 대상의 번역이 보임)
    $dupes = New-Object System.Collections.Generic.List[object]
    foreach ($ovk in $script:OthVer.Keys) { [void]$meta.Append('W').Append($US).Append($ovk).Append($US).Append($script:OthVer[$ovk]).Append("`r`n") }
    if ($dupOn -and (Test-Path -LiteralPath $rKo) -and $othKo.Count -gt 0) {
        foreach ($f in (Get-ChildItem -LiteralPath $rKo -Filter '*.cfg' -File)) {
            if ($f.BaseName.StartsWith('_')) { continue }
            $m = Get-ModFromFile $f.BaseName $all
            if ($m -eq $null) { $m = Get-CfgMod $f.BaseName }
            if ($target -ne $null -and $m -ne $target.Name) { continue }
            foreach ($e in (Parse-Cfg (Read-TextUtf8 $f.FullName))) {
                $ok = $e.FullKey
                $ol = $null
                if (-not $othKo.TryGetValue($ok, [ref]$ol)) { continue }
                # 다른 번역이 여럿이면 RS로 이어 붙임 (모두 같아야 같음)
                $same = $true
                foreach ($x in $ol) { if ($x.Val.Trim() -cne $e.Value.Trim()) { $same = $false } }
                $ov = (@($ol | ForEach-Object { $_.Val })) -join $RS
                $osrc = (@($ol | ForEach-Object { $_.Src + $GS + $_.File + $GS + $_.Inst })) -join $RS
                # 원문 (그 모드의 영어)
                $dEn = ''
                if ($script:enSrc.ContainsKey($e.FullKey)) { foreach ($x in $script:enSrc[$e.FullKey]) { if ($x.Mod -eq $m) { $dEn = [string]$x.Value } } }
                $dupes.Add([pscustomobject]@{ Mod = $m; FullKey = $e.FullKey; Mine = $e.Value; Other = $ov; Src = $osrc; Same = $same; En = $dEn })
                $sf = '0'; if ($same) { $sf = '1' }
                [void]$meta.Append('D').Append($US).Append($SuppName).Append($US).Append($m).Append($US).Append($e.FullKey).Append($US).Append($sf).Append($US).Append($e.Value).Append($US).Append($ov).Append($US).Append($osrc).Append($US).Append($dEn).Append("`r`n")
            }
        }
    }
    Write-TextUtf8 (Join-Path $outDir '.병합정보.txt') $meta.ToString()

    # 삭제된 번역 키
    $orphanLines = New-Object System.Collections.Generic.List[string]
    $orphanTotal = 0
    foreach ($mn in ($koAttr.Keys | Sort-Object)) {
        if ($target -ne $null -and $mn -ne $target.Name) { continue }
        if ($depOf.ContainsKey($mn) -and $depOf[$mn].IsOfficial) { continue }
        $orph = @($koAttr[$mn] | Where-Object { -not $enAll.Contains($_) -and -not $_.StartsWith('mod-name.') -and -not $_.StartsWith('mod-description.') } | Sort-Object)
        if ($orph.Count -eq 0) { continue }
        $orphanTotal += $orph.Count
        # 출처별 개수
        $bySrc = [ordered]@{}
        $srcOf = @{}
        $w = 0
        foreach ($k in $orph) {
            $sl = '?'
            if ($koSrc.ContainsKey($mn + $US + $k)) { $sl = $koSrc[$mn + $US + $k] }
            $srcOf[$k] = $sl
            foreach ($one in $sl.Split(',')) { $o = $one.Trim(); $bySrc[$o] = [int]$bySrc[$o] + 1 }
            if ($k.Length -gt $w) { $w = $k.Length }
        }
        $cnt = @(); foreach ($o in $bySrc.Keys) { $cnt += "$o $($bySrc[$o])" }
        $orphanLines.Add("  ${mn}: $($orph.Count)개 ($($cnt -join ', '))")
        foreach ($k in $orph) { $orphanLines.Add(("    {0}   ({1})" -f $k.PadRight($w), $srcOf[$k])) }
    }

    $sum = New-Object System.Text.StringBuilder
    [void]$sum.Append("미번역 키 추출 결과 ($(Get-Date -Format 'yyyy-MM-dd HH:mm'), 모드 번역 도우미 $ToolVersion)`r`n")
    [void]$sum.Append("추출 형식: $($opt.Format)")
    if (-not $opt.ModNames) { [void]$sum.Append(" / 모드 이름·설명 제외") }
    if ($opt.Fill) { [void]$sum.Append(" / 사전 번역으로 미리 채움 ${totalF}개") }
    elseif ($opt.Glossary -ne $null) { [void]$sum.Append(" / 사전 추천 포함") }
    [void]$sum.Append("`r`n")
    [void]$sum.Append("mods 폴더: $modsDir`r`n")
    if ($target -ne $null) {
        $state = ''; if ($targetOff) { $state = ' (모드 목록에서 비활성화됨)' }
        [void]$sum.Append("대상 모드: $($target.Name) $($target.Version)$state`r`n")
    } else {
        [void]$sum.Append("검사한 모드: $($active.Count)개 (모두 번역됨: ${doneCount}개)`r`n")
    }
    if ($transOnly.Count -gt 0) { [void]$sum.Append("번역 제공 모드: $($transOnly -join ', ')`r`n") }
    [void]$sum.Append("합계: 미번역 ${totalN}개 / 원문 변경 ${totalC}개`r`n")
    [void]$sum.Append("제외: 번역할 내용 없음 ${exclAuto}개 / 번역제외.txt ${exclManual}개`r`n")
    if ($koUpdated -gt 0) { [void]$sum.Append("원문과 함께 번역도 바뀐 키: ${koUpdated}개 (새 원문에 맞춘 번역으로 보고 원문 변경에서 뺌)`r`n") }
    if ($totalP + $totalW -gt 0) { [void]$sum.Append("다른 출처의 문구를 바꾸는 키: 조건부 ${totalP}개 / 주의 ${totalW}개 (cfg 파일의 [조건부], [주의] 표시 참고)`r`n") }
    if ($firstRun) { [void]$sum.Append("※ 첫 실행이라 원문 변경 감지는 다음 실행부터 동작합니다.`r`n") }
    [void]$sum.Append("`r`n[모드별]`r`n")
    if ($summaryRows.Count -eq 0) { [void]$sum.Append("  미번역 키가 없습니다.`r`n") }
    foreach ($row in $summaryRows) { [void]$sum.Append($row).Append("`r`n") }
    if ($reclass.Count -gt 0) {
        [void]$sum.Append("`r`n[조건부로 옮길 기존 번역] ${SuppTitle}의 일반 번역 중 다른 출처의 개체 문구를 바꾸는 키 (다음 병합 때 조건부 번역으로 옮깁니다)`r`n")
        $rm = ''
        foreach ($r in ($reclass | Sort-Object Mod, FullKey)) {
            if ($r.Mod -ne $rm) {
                $rm = $r.Mod
                $rc = 0; foreach ($x in $reclass) { if ($x.Mod -eq $rm) { $rc++ } }
                [void]$sum.Append("  ${rm}: ${rc}개`r`n")
            }
            [void]$sum.Append("    $($r.FullKey)   ($($r.From)의 문구)`r`n")
        }
    }
    # 다른 번역 모드와 겹치는 번역: 전체 목록은 따로 파일로, 요약에는 모드별 개수와 새 키만
    # "확인한 키" 기록은 병합에서 겹치는 번역 질문에 답할 때 저장함 (추출만 다시 해서는 확인한 것이 되지 않음)
    $dupNew = 0
    if ($dupes.Count -gt 0) {
        $dupLog = Join-Path $ToolDir '.데이터\겹치는 번역 기록.txt'
        $seenD = New-Object 'System.Collections.Generic.Dictionary[string,string]'
        if (Test-Path -LiteralPath $dupLog) {
            foreach ($line in [IO.File]::ReadAllLines($dupLog, [Text.Encoding]::UTF8)) {
                $lp = $line.Split([char[]]@($US), 4)
                if ($lp.Count -ge 4) { $seenD[$lp[0] + $US + $lp[1] + $US + $lp[2]] = $lp[3] }
            }
        }
        foreach ($d in $dupes) {
            $sk = $SuppName + $US + $d.Mod + $US + $d.FullKey
            $sv = $d.Mine + $US + $d.Other
            $isNew = (-not $seenD.ContainsKey($sk)) -or ($seenD[$sk] -cne $sv)
            $d | Add-Member -NotePropertyName IsNew -NotePropertyValue $isNew
            if ($isNew) { $dupNew++ }
        }
        [void]$sum.Append((Write-DupReport $dupes $outDir))
    }
    # 포크 모드 번역 확인: 전체 목록은 따로 파일로, 요약에는 모드별 개수와 처음 나온 키만
    $forkNew = 0
    $forkFile = Join-Path $outDir '포크 모드 번역 확인.txt'
    $forkLog = Join-Path $ToolDir '.데이터\포크 모드 번역 기록.txt'
    if ($borrowed.Count -gt 0) {
        $seen = New-Object 'System.Collections.Generic.Dictionary[string,string]'
        if (Test-Path -LiteralPath $forkLog) {
            foreach ($line in [IO.File]::ReadAllLines($forkLog, [Text.Encoding]::UTF8)) {
                $lp = $line.Split([char[]]@($US), 3)
                if ($lp.Count -ge 3) { $seen[$lp[0] + $US + $lp[1]] = $lp[2] }
            }
        }
        foreach ($b in $borrowed) {
            $sk = $b.Mod + $US + $b.FullKey
            $isNew = (-not $seen.ContainsKey($sk)) -or ($seen[$sk] -cne $b.En)
            $b | Add-Member -NotePropertyName IsNew -NotePropertyValue $isNew
            if ($isNew) { $forkNew++ }
            $seen[$sk] = $b.En
        }
        $lg = New-Object System.Text.StringBuilder
        foreach ($kv in $seen.GetEnumerator()) { [void]$lg.Append($kv.Key).Append($US).Append($kv.Value).Append("`r`n") }
        Write-TextUtf8 $forkLog $lg.ToString()

        $hdr = "설치되지 않은 다른 모드(예: 포크의 원래 모드)용 번역이 적용되는 키입니다.`r`n포크에서 영어를 바꿨다면 번역이 맞지 않을 수 있으니 확인하세요. 한글화 보충이나 개인용 번역에 넣으면 목록에서 빠집니다.`r`n"
        $ff = New-Object System.Text.StringBuilder
        [void]$ff.Append("포크 모드 번역 확인 ($(Get-Date -Format 'yyyy-MM-dd HH:mm'))`r`n").Append($hdr)
        [void]$sum.Append("`r`n[포크 모드 번역 확인] ").Append($hdr)
        # 모드별 개수, 새로 나온 수, 출처 (한 번에 모음)
        $gCnt = @{}; $gNew = @{}; $gFrom = @{}
        foreach ($b in $borrowed) {
            $gCnt[$b.Mod] = [int]$gCnt[$b.Mod] + 1
            if ($b.IsNew) { $gNew[$b.Mod] = [int]$gNew[$b.Mod] + 1 }
            if (-not $gFrom.ContainsKey($b.Mod)) { $gFrom[$b.Mod] = New-Object System.Collections.Generic.List[string] }
            foreach ($one in $b.From.Split(@(' / '), [StringSplitOptions]::None)) { if (-not $gFrom[$b.Mod].Contains($one)) { $gFrom[$b.Mod].Add($one) } }
        }
        $bm = ''
        foreach ($b in $borrowed) {
            if ($b.Mod -ne $bm) {
                $bm = $b.Mod
                $fr = $gFrom[$bm] -join ' / '
                $nn = [int]$gNew[$bm]
                $line = "  ${bm}: $($gCnt[$bm])개 ($fr)"
                [void]$ff.Append("`r`n").Append($line).Append("`r`n")
                if ($nn -gt 0) { $line += " - 새로 나온 것 ${nn}개" }
                [void]$sum.Append($line).Append("`r`n")
            }
            $detail = "    $($b.FullKey)`r`n      영어: $($b.En)`r`n      번역: $($b.Ko)`r`n"
            [void]$ff.Append($detail)
            if ($b.IsNew) { [void]$sum.Append($detail) }
        }
        [void]$sum.Append("  전체 목록: 포크 모드 번역 확인.txt`r`n")
        Write-TextUtf8 $forkFile $ff.ToString()
    }
    if ($orphOn) {
        [void]$sum.Append("`r`n[원본에서 삭제된 번역 키] 번역에는 남아 있지만 원본 모드에는 더 이상 없는 키 (자동으로 지우지 않음, 괄호 안은 그 번역이 든 모드)`r`n")
        if ($orphanLines.Count -eq 0) { [void]$sum.Append("  없음`r`n") }
        foreach ($l in $orphanLines) { [void]$sum.Append($l).Append("`r`n") }
    }
    Write-TextUtf8 (Join-Path $outDir '요약.txt') $sum.ToString()

    Save-Snapshot $snapPath $snap
    Save-Snapshot $koSnapPath $koSnap

    Write-Host ''
    if ($orphOn) { Write-Host "완료: 미번역 ${totalN}개 / 원문 변경 ${totalC}개 / 삭제된 번역 키 ${orphanTotal}개" -ForegroundColor Green }
    else { Write-Host "완료: 미번역 ${totalN}개 / 원문 변경 ${totalC}개" -ForegroundColor Green }
    if ($dupes.Count -gt 0) {
        $dS = @($dupes | Where-Object { $_.Same }).Count
        $dD = $dupes.Count - $dS
        $tail = " (전체: 같음 ${dS}개 / 다름 ${dD}개)"
        if ($dupNew -gt 0) { $tail = " (전체: 같음 ${dS}개 / 다름 ${dD}개, 겹치는 번역 확인.txt 참고, 병합할 때 정리할지 묻습니다. 사용설명서 8번 참고)" }
        Write-DupCount $dupNew $tail
    }
    if ($borrowed.Count -gt 0) { Write-Host "포크 모드 번역 확인: $($borrowed.Count)개 (새로 나온 것 ${forkNew}개, 포크 모드 번역 확인.txt 참고)" }
    if ($reclass.Count -gt 0) { Write-Host "기존 번역 중 조건부로 옮길 것: $($reclass.Count)개 (요약.txt 참고, 다음 병합 때 옮깁니다)" -ForegroundColor Yellow }
    if ($exclAuto + $exclManual -gt 0) { Write-Host "제외: 번역할 내용 없음 ${exclAuto}개 / 번역제외.txt ${exclManual}개" }
    if ($koUpdated -gt 0) { Write-Host "원문과 함께 번역도 바뀐 키 ${koUpdated}개는 원문 변경에서 뺐습니다." }
    if ($firstRun) { Write-Host '첫 실행이라 원문 변경 감지는 다음 실행부터 동작합니다.' }
    if ($totalF -gt 0) { Write-Host "사전 번역으로 미리 채운 줄 ${totalF}개: [사전 채움] 표시를 확인한 뒤 병합하세요." -ForegroundColor Yellow }
    Write-Host "결과 폴더: $outDir"
    if ($opt.Format -eq 'csv' -and ($totalN + $totalC) -gt 0) {
        Write-Host "모드이름.csv 파일을 엑셀 등으로 열어 '번역' 열에 한국어를 적고 저장한 뒤 모드 번역 도우미.bat을 실행하세요."
    }
}


# UTF-8 파일인지 확인 (UTF-8로 읽을 수 없는 바이트가 있으면 $false)
function Test-Utf8([string]$Path) {
    try {
        $strict = New-Object System.Text.UTF8Encoding($false, $true)
        [void]$strict.GetString([IO.File]::ReadAllBytes($Path))
        return $true
    } catch { return $false }
}

# UTF-8로 읽되, UTF-8이 아니면 한국어 Windows 기본 인코딩(CP949)으로 읽음 (엑셀 "CSV" 저장 대비)
function Read-TextAuto([string]$Path) {
    $bytes = [IO.File]::ReadAllBytes($Path)
    try {
        $strict = New-Object System.Text.UTF8Encoding($false, $true)
        $t = $strict.GetString($bytes)
    } catch {
        $t = [Text.Encoding]::GetEncoding(949).GetString($bytes)
    }
    return $t.TrimStart([char]0xFEFF)
}

# CSV 읽기 (따옴표, 줄바꿈 포함 칸 지원). 구분자는 첫 줄을 보고 , ; 탭 중에서 고름
function Parse-Csv([string]$Text) {
    $rows = New-Object System.Collections.Generic.List[object]
    $nl = $Text.IndexOf("`n"); if ($nl -lt 0) { $nl = $Text.Length }
    $first = $Text.Substring(0, $nl)
    $sep = ','
    if (-not $first.Contains(',')) { if ($first.Contains("`t")) { $sep = "`t" } elseif ($first.Contains(';')) { $sep = ';' } }
    $row = New-Object System.Collections.Generic.List[string]
    $f = New-Object System.Text.StringBuilder
    $inQ = $false; $i = 0; $n = $Text.Length
    while ($i -lt $n) {
        $c = $Text[$i]
        if ($inQ) {
            if ($c -eq '"') {
                if ($i + 1 -lt $n -and $Text[$i + 1] -eq '"') { [void]$f.Append('"'); $i += 2; continue }
                $inQ = $false; $i++; continue
            }
            [void]$f.Append($c); $i++; continue
        }
        if ($c -eq '"') { $inQ = $true; $i++; continue }
        if ([string]$c -eq $sep) { $row.Add($f.ToString()); [void]$f.Clear(); $i++; continue }
        if ($c -eq "`r") { $i++; continue }
        if ($c -eq "`n") {
            $row.Add($f.ToString()); [void]$f.Clear()
            $rows.Add($row.ToArray()); $row = New-Object System.Collections.Generic.List[string]
            $i++; continue
        }
        [void]$f.Append($c); $i++
    }
    if ($f.Length -gt 0 -or $row.Count -gt 0) { $row.Add($f.ToString()); $rows.Add($row.ToArray()) }
    return ,$rows
}

# 추출 결과 csv(모드이름.csv) 읽기: 항목 목록(Parse-Cfg와 같은 형태)
function Read-CsvTranslations([string]$Path) {
    $name = Split-Path -Leaf $Path
    $rows = Parse-Csv (Read-TextAuto $Path)
    $list = New-Object System.Collections.Generic.List[object]
    if ($rows.Count -lt 1) { return ,$list }
    $head = @($rows[0] | ForEach-Object { $_.Trim() })
    $ci = @{}
    for ($x = 0; $x -lt $head.Count; $x++) { $ci[$head[$x]] = $x }
    foreach ($need in @('섹션', '키', '번역')) {
        if (-not $ci.ContainsKey($need)) { throw "${name}에 '$need' 열이 없습니다. 첫 줄(열 이름)을 지우거나 바꾸지 마세요." }
    }
    for ($r = 1; $r -lt $rows.Count; $r++) {
        $row = $rows[$r]
        if ($row.Count -le $ci['번역'] -or $row.Count -le $ci['키']) { continue }
        $sec = $row[$ci['섹션']].Trim(); $key = $row[$ci['키']].Trim()
        $val = $row[$ci['번역']]
        if (-not $key) { continue }
        $fk = if ($sec -eq '') { $key } else { "$sec.$key" }
        $list.Add([pscustomobject]@{ Section = $sec; Key = $key; Value = $val; FullKey = $fk })
    }
    return ,$list
}

# 보충 번역 파일 하나를 읽고, 병합 항목을 반영해 다시 씀
# NoOverwrite: 보충 모드에 이미 있는 키는 바꾸지 않음. 반환값: 실제로 반영한 키 개수
function Update-SuppFile([string]$Path, [string]$ModName, $Merges, [bool]$NoOverwrite, [bool]$DryRun = $false) {
    $order = New-Object System.Collections.Generic.List[string]
    $secs = New-Object 'System.Collections.Generic.Dictionary[string,object]'

    $existing = New-Object System.Collections.Generic.List[object]
    if (Test-Path -LiteralPath $Path) { foreach ($e in (Parse-Cfg (Read-TextUtf8 $Path))) { $existing.Add($e) } }

    $applied = 0
    foreach ($pass in 0, 1) {
        $src = $existing
        if ($pass -eq 1) { $src = $Merges }
        foreach ($e in $src) {
            if (-not $secs.ContainsKey($e.Section)) {
                $secs[$e.Section] = [pscustomobject]@{
                    Keys = (New-Object System.Collections.Generic.List[string])
                    Vals = (New-Object 'System.Collections.Generic.Dictionary[string,string]')
                    Old  = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                    OldVals = (New-Object 'System.Collections.Generic.Dictionary[string,string]')
                }
                $order.Add($e.Section)
            }
            $s = $secs[$e.Section]
            if ($pass -eq 0) {
                if (-not $s.Vals.ContainsKey($e.Key)) { $s.Keys.Add($e.Key) }
                $s.Vals[$e.Key] = $e.Value
                $s.OldVals[$e.Key] = $e.Value
                [void]$s.Old.Add($e.Key)
            } else {
                if ($NoOverwrite -and $s.Old.Contains($e.Key)) { continue }
                if (-not $s.Vals.ContainsKey($e.Key)) { $s.Keys.Add($e.Key) }
                $s.Vals[$e.Key] = $e.Value
                $applied++
            }
        }
    }
    if ($order.Remove('')) { $order.Insert(0, '') }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("; $SuppTitle - $ModName`r`n")
    [void]$sb.Append("; 모드 번역 도우미.bat이 자동으로 관리하는 파일입니다.`r`n")
    foreach ($sn in $order) {
        [void]$sb.Append("`r`n")
        if ($sn -ne '') { [void]$sb.Append("[$sn]`r`n") }
        $s = $secs[$sn]
        foreach ($k in $s.Keys) { [void]$sb.Append($k).Append('=').Append($s.Vals[$k]).Append("`r`n") }
    }
    if ($DryRun) { return $sb.ToString() }
    Write-TextUtf8 $Path $sb.ToString()

    # 체인지로그용: 새로 생긴 키와 값이 바뀐 키 세기
    $added = 0; $changed = 0
    foreach ($sn in $order) {
        $s = $secs[$sn]
        foreach ($k in $s.Keys) {
            if (-not $s.Old.Contains($k)) { $added++ }
            elseif ($s.OldVals[$k] -cne $s.Vals[$k]) { $changed++ }
        }
    }
    return [pscustomobject]@{ Applied = $applied; Added = $added; Changed = $changed }
}

# ===== 직접 만든 번역 모드: 사라질 내용이 있으면 쓰기 전에 묻기 =====
# cfg 파일이 이미 도구 형식(병합할 때 다시 써도 바뀌는 것이 없음)인지
function Test-CfgToolFormat([string]$Path, [string]$ModName) {
    if (-not (Test-Path -LiteralPath $Path)) { return $true }
    $norm = { param($t) (($t -replace "^\uFEFF", '') -replace "`r`n", "`n").TrimEnd() }
    $cur = & $norm (Read-TextUtf8 $Path)
    $want = & $norm (Update-SuppFile $Path $ModName @() $false $true)
    return ($cur -ceq $want)
}

# 다시 쓰면 주석·순서가 바뀌는 cfg 파일이 있으면 목록을 보여 주고 물음. Paths: 쓸 파일 -> 모드 이름
function Confirm-CustomCfgRewrite($Paths, [string]$Verb) {
    if (-not $IsCustom) { return $true }
    $lose = New-Object System.Collections.Generic.List[string]
    foreach ($p in $Paths.Keys) { if (-not (Test-CfgToolFormat $p $Paths[$p])) { $lose.Add((Split-Path -Leaf $p)) } }
    if ($lose.Count -eq 0) { return $true }
    Write-Host ''
    Write-Host "[주의] 직접 만든 번역 모드의 cfg 파일 $($lose.Count)개를 도구 형식으로 다시 씁니다." -ForegroundColor Yellow
    Write-Host '       주석이 사라지고 줄 순서와 서식이 바뀝니다. (병합 전 상태는 보관\번역 모드 백업에 남음)' -ForegroundColor Yellow
    $show = @($lose | Select-Object -First 10)
    Write-Host ('       ' + ($show -join ', ') + $(if ($lose.Count -gt 10) { " 외 $($lose.Count - 10)개" } else { '' }))
    $a = ([string](Read-Wait "그래도 ${Verb}할까요? (Y/N, Enter: N)")).Trim()
    return ($a -eq 'y' -or $a -eq 'Y')
}

# 직접 만든 번역 모드에 도구 것이 아닌 data-final-fixes.lua가 있는지 (도구 스크립트는 첫 줄로 알아봄)
function Test-CondScriptForeign([string]$Supp) {
    $dff = Join-Path $Supp 'data-final-fixes.lua'
    if (-not (Test-Path -LiteralPath $dff)) { return $false }
    $first = ((Read-TextUtf8 $dff) -replace "^\uFEFF", '').TrimStart().Split("`n")[0]
    return (-not $first.StartsWith('-- 모드 번역 도우미 스크립트 버전:'))
}

# 조건부 번역 스크립트로 바꿔도 되는지 물음 (N이면 이번에는 조건부 번역을 쓰지 않음)
function Confirm-CondScriptReplace([string]$Supp) {
    if (-not $IsCustom -or -not (Test-CondScriptForeign $Supp)) { return $true }
    Write-Host ''
    Write-Host '[주의] 이 모드의 data-final-fixes.lua를 도구의 조건부 번역 스크립트로 바꿉니다.' -ForegroundColor Yellow
    Write-Host '       원래 내용은 사라집니다. (보관\번역 모드 백업에는 남음)' -ForegroundColor Yellow
    $a = ([string](Read-Wait '그래도 바꿀까요? (Y/N, Enter: N)')).Trim()
    if ($a -eq 'y' -or $a -eq 'Y') { return $true }
    Write-Host '  data-final-fixes.lua는 그대로 두고, 이번에는 조건부 번역 없이 일반 번역으로 넣습니다.'
    return $false
}

# ===== 조건부 번역 =====
# 다른 출처(기본 게임, 다른 모드)의 게임 개체 문구를 바꾸는 번역은 locale\<언어>\_conditional.cfg에
# "모드:섹션:이름" 키로 저장하고, data-final-fixes.lua가 그 모드가 켜져 있을 때만 적용함

# 조건부 번역을 적용하는 스크립트 (모드에 없거나 도구 버전이 다르면 이 내용으로 갱신)
$CondScript = @'
-- 모드 번역 도우미 스크립트 버전: @@VER@@
-- 한글화 보충(Korean Translation Supplement)
-- 다른 모드가 바꾼 기본 게임·다른 모드 문구의 번역을, 그 모드가 켜져 있을 때만 적용합니다.
-- 목록(conditional.lua)과 번역(locale/*/_conditional.cfg)은 모드 번역 도우미.bat이 자동으로 만듭니다.

local list = require("conditional")

local FIELDS = {
  ["name"] = "localised_name",
  ["description"] = "localised_description",
  ["factoriopedia-description"] = "factoriopedia_description",
}

-- defines.prototypes가 없을 때 쓰는 아이템 종류 목록
local ITEM_TYPES = {
  "item", "ammo", "capsule", "gun", "item-with-entity-data", "item-with-label", "item-with-inventory",
  "blueprint-book", "item-with-tags", "selection-tool", "blueprint", "copy-paste-tool",
  "deconstruction-item", "spidertron-remote", "upgrade-item", "module", "rail-planner",
  "space-platform-starter-pack", "tool", "armor", "repair-tool",
}

local function types_of(base)
  local dp = defines and defines.prototypes
  if dp and dp[base] then
    local t = {}
    for k in pairs(dp[base]) do t[#t + 1] = k end
    return t
  end
  if base == "item" then return ITEM_TYPES end
  if base == "space-location" then return { "space-location", "planet" } end
  if base == "entity" or base == "equipment" then
    -- 모든 종류에서 이름이 같은 개체/장비를 찾음
    local t = {}
    for typ, protos in pairs(data.raw) do
      local _, p = next(protos or {})
      if type(p) == "table" then
        if base == "entity" and (p.collision_box or p.selection_box or p.max_health) and not p.stack_size then t[#t + 1] = typ end
        if base == "equipment" and p.shape then t[#t + 1] = typ end
      end
    end
    return t
  end
  return { base }
end

local type_cache = {}
local function find(base, name)
  local types = type_cache[base]
  if not types then types = types_of(base); type_cache[base] = types end
  local found = {}
  for _, typ in pairs(types) do
    local protos = data.raw[typ]
    if protos and protos[name] then found[#found + 1] = protos[name] end
  end
  return found
end

-- 이 스크립트가 만든 { "?", { 번역 키 }, ..., { default_key } } 표 (같은 문구에 번역이 여러 개 걸릴 때 알아보는 용도)
local made = setmetatable({}, { __mode = "k" })

-- 키만 바꾼 표 (매개변수는 그대로)
local function with_key(k, src)
  local t = { k }
  for i = 2, #src do t[i] = src[i] end
  return t
end

-- orig 안에서 첫 원소가 default_key인 표를 찾아 그 자리만 { "?", { key, ... }, { default_key, ... } }로 바꿈
-- 다른 모드가 덧붙인 나머지 구조는 그대로 두고, 원래 표는 다른 곳과 공유될 수 있어 고치지 않고 바뀐 경로만 새로 만듦
-- 찾지 못하면 nil
local function swap_key(node, key, default_key, depth)
  if type(node) ~= "table" or depth > 20 then return nil end
  if made[node] == default_key then
    -- 이미 다른 모드의 번역 키가 걸린 자리: 나중 것이 먼저 쓰이도록 맨 앞에 넣음
    local t = { "?", with_key(key, node[#node]) }
    for i = 2, #node do t[#t + 1] = node[i] end
    made[t] = default_key
    return t
  end
  if node[1] == default_key then
    local t = { "?", with_key(key, node), node }
    made[t] = default_key
    return t
  end
  local new
  for i = 2, #node do
    local r = swap_key(node[i], key, default_key, depth + 1)
    if r then
      if not new then
        new = {}
        for j = 1, #node do new[j] = node[j] end
      end
      new[i] = r
    end
  end
  return new
end

-- 번역 키가 없을 때는 원래 문구가 나오도록 "?" 대체 목록으로 넣음
-- orig: 원래 지정된 문구, default_key: 따로 지정되지 않았을 때 쓰이는 키
-- orig 안에 default_key가 있으면 그 자리만 바꾸고, 없으면 orig 전체를 감쌈
local function localised(key, orig, default_key, field)
  if orig ~= nil then
    local s = swap_key(orig, key, default_key, 0)
    if s then return s end
  end
  local t = { "?", { key } }
  if orig ~= nil then t[#t + 1] = orig else t[#t + 1] = { default_key } end
  if field ~= "localised_name" then t[#t + 1] = "" end
  return t
end

-- 아이템 이름이 개체/장비 이름을 따라가는 경우가 많아서, 이름이 따로 지정되지 않은 아이템에도 적용
local function apply_to_items(field, key, default_key, check)
  for _, typ in pairs(types_of("item")) do
    for _, item in pairs(data.raw[typ] or {}) do
      if check(item) and item[field] == nil then item[field] = localised(key, nil, default_key, field) end
    end
  end
end

for _, e in ipairs(list) do
  local mod, section, name = e[1], e[2], e[3]
  if mods[mod] then
    local base, kind = section:match("^(.-)%-(factoriopedia%-description)$")
    if not base then base, kind = section:match("^(.-)%-(name)$") end
    if not base then base, kind = section:match("^(.-)%-(description)$") end
    local field = kind and FIELDS[kind]
    if field then
      local key = "kts-cond." .. mod .. ":" .. section .. ":" .. name
      local default_key = section .. "." .. name
      for _, p in pairs(find(base, name)) do p[field] = localised(key, p[field], default_key, field) end
      if base == "entity" then
        apply_to_items(field, key, default_key, function(item) return item.place_result == name end)
      elseif base == "equipment" then
        apply_to_items(field, key, default_key, function(item) return item.place_as_equipment_result == name end)
      elseif base == "item" and field == "localised_name" then
        local r = data.raw.recipe and data.raw.recipe[name]
        if r and r.localised_name == nil then r.localised_name = localised(key, nil, default_key, field) end
      end
    end
  end
end
'@

# 조건부 번역 읽기: Mod, FullKey(섹션.이름), Value
function Read-Cond([string]$Supp, [string]$Lang) {
    $out = New-Object System.Collections.Generic.List[object]
    $path = Join-Path $Supp "locale\$Lang\_conditional.cfg"
    if (-not (Test-Path -LiteralPath $path)) { return ,$out }
    foreach ($e in (Parse-Cfg (Read-TextUtf8 $path))) {
        $p = $e.Key.Split(':')
        if ($p.Count -lt 3) { continue }
        $out.Add([pscustomobject]@{ Mod = $p[0]; FullKey = ($p[1] + '.' + ($p[2..($p.Count - 1)] -join ':')); Value = $e.Value })
    }
    return ,$out
}

function Write-CondCfg([string]$Path, $Map, [string]$Header) {
    $dir = Split-Path -Parent $Path
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append($Header)
    [void]$sb.Append("`r`n[kts-cond]`r`n")
    foreach ($k in ($Map.Keys | Sort-Object { $_.ToLowerInvariant() })) {
        $p = $k.Split([char[]]@($US), 2)
        $i = $p[1].IndexOf('.')
        [void]$sb.Append($p[0]).Append(':').Append($p[1].Substring(0, $i)).Append(':').Append($p[1].Substring($i + 1)).Append('=').Append($Map[$k]).Append("`r`n")
    }
    Write-TextUtf8 $Path $sb.ToString()
}

function Lua-Str([string]$s) { return '"' + $s.Replace('\', '\\').Replace('"', '\"') + '"' }

# 조건부 번역 저장 (ko, en cfg와 conditional.lua)
function Save-Cond([string]$Supp, $Ko, $En) {
    Write-CondCfg (Join-Path $Supp 'locale\ko\_conditional.cfg') $Ko ("; $SuppTitle - 조건부 번역`r`n; 다른 모드가 바꾼 문구의 번역입니다. 키 앞의 모드가 활성화되어 있을 때만 적용됩니다.`r`n; 모드 번역 도우미.bat이 자동으로 관리하는 파일입니다.`r`n")
    Write-CondCfg (Join-Path $Supp 'locale\en\_conditional.cfg') $En ("; Korean Translation Supplement - conditional strings (English originals, used as fallback)`r`n; 모드 번역 도우미.bat이 자동으로 관리하는 파일입니다.`r`n")
    $lua = New-Object System.Text.StringBuilder
    [void]$lua.Append("-- 모드 번역 도우미.bat이 자동으로 만드는 파일입니다. 직접 고치지 마세요.`n")
    [void]$lua.Append("-- { 모드, 섹션, 이름 } : 모드가 켜져 있을 때 kts-cond.모드:섹션:이름 번역을 적용`n")
    [void]$lua.Append("return {`n")
    foreach ($k in ($Ko.Keys | Sort-Object { $_.ToLowerInvariant() })) {
        $p = $k.Split([char[]]@($US), 2)
        $i = $p[1].IndexOf('.')
        [void]$lua.Append('  { ').Append((Lua-Str $p[0])).Append(', ').Append((Lua-Str $p[1].Substring(0, $i))).Append(', ').Append((Lua-Str $p[1].Substring($i + 1))).Append(" },`n")
    }
    [void]$lua.Append("}`n")
    Write-TextUtf8 (Join-Path $Supp 'conditional.lua') $lua.ToString()
    Update-CondScript $Supp
}

# data-final-fixes.lua가 없거나 도구에 든 스크립트와 내용이 다르면 갱신
function Update-CondScript([string]$Supp) {
    $dff = Join-Path $Supp 'data-final-fixes.lua'
    $want = ($CondScript -replace "`r`n", "`n").Replace('@@VER@@', $ToolVersion)
    $cur = $null
    if (Test-Path -LiteralPath $dff) { $cur = (Read-TextUtf8 $dff) -replace "`r`n", "`n" }
    if ($cur -cne $want) {
        Write-TextUtf8 $dff $want
        if ($cur -ne $null) { Write-Host "  조건부 번역 스크립트(data-final-fixes.lua)를 도구 버전 ${ToolVersion}에 맞게 갱신했습니다." }
    }
}

# 조건부 번역 병합. Merges: 모드 -> 항목 목록(Section, Key, FullKey, Value, En). 반환값: 모드 -> Added/Changed
function Update-Cond([string]$Supp, [string]$KoDir, $Merges) {
    $ko = [ordered]@{}; $en = [ordered]@{}
    foreach ($c in (Read-Cond $Supp 'ko')) { $ko[$c.Mod + $US + $c.FullKey] = $c.Value }
    foreach ($c in (Read-Cond $Supp 'en')) { $en[$c.Mod + $US + $c.FullKey] = $c.Value }
    $res = @{}
    foreach ($mod in $Merges.Keys) {
        $a = 0; $ch = 0
        $normal = Find-SuppCfg $KoDir $mod
        if (-not $normal) { $normal = Join-Path $KoDir ($mod + '.cfg') }
        $moved = @{}
        if (Test-Path -LiteralPath $normal) { foreach ($e in (Parse-Cfg (Read-TextUtf8 $normal))) { $moved[$e.FullKey] = $e.Value } }
        $remove = New-Object System.Collections.Generic.List[string]
        foreach ($e in $Merges[$mod]) {
            $k = $mod + $US + $e.FullKey
            $prev = $null
            if ($ko.Contains($k)) { $prev = $ko[$k] }
            elseif ($moved.ContainsKey($e.FullKey)) { $prev = $moved[$e.FullKey] }   # 일반 번역에서 옮겨 오는 키
            if ($moved.ContainsKey($e.FullKey)) { $remove.Add($e.FullKey) }
            if ($prev -eq $null) { $a++ } elseif ($prev -cne $e.Value) { $ch++ }
            $ko[$k] = $e.Value
            $en[$k] = $e.En
        }
        if ($remove.Count -gt 0) { Remove-SuppKeys $normal $remove }
        $res[$mod] = [pscustomobject]@{ Applied = $Merges[$mod].Count; Added = $a; Changed = $ch }
    }
    Save-Cond $Supp $ko $en
    return $res
}

# 일반 번역 파일에서 키 지우기 (조건부로 옮긴 키). 남은 키가 없으면 파일도 지움
function Remove-SuppKeys([string]$Path, $FullKeys) {
    $rm = [System.Collections.Generic.HashSet[string]]::new([string[]]@($FullKeys), [StringComparer]::Ordinal)
    $lines = [IO.File]::ReadAllLines($Path, [Text.Encoding]::UTF8)
    $out = New-Object System.Collections.Generic.List[string]
    $sec = ''
    foreach ($l in $lines) {
        $t = $l.Trim()
        if ($t.StartsWith('[') -and $t.Contains(']')) { $sec = $t.Substring(1, $t.IndexOf(']') - 1).Trim() }
        elseif (-not $t.StartsWith(';') -and -not $t.StartsWith('#') -and $l.IndexOf('=') -gt 0) {
            $k = $l.Substring(0, $l.IndexOf('=')).Trim()
            $fk = $k; if ($sec) { $fk = "$sec.$k" }
            if ($rm.Contains($fk)) { continue }
        }
        $out.Add($l)
    }
    # 빈 섹션 지우기
    $res = New-Object System.Collections.Generic.List[string]
    $i = 0; $any = $false
    while ($i -lt $out.Count) {
        $t = $out[$i].Trim()
        if ($t.StartsWith('[') -and $t.Contains(']')) {
            $j = $i + 1; $has = $false
            while ($j -lt $out.Count -and -not ($out[$j].Trim().StartsWith('[') -and $out[$j].Contains(']'))) {
                if ($out[$j].IndexOf('=') -gt 0 -and -not $out[$j].Trim().StartsWith(';')) { $has = $true }
                $j++
            }
            if ($has) { for ($x = $i; $x -lt $j; $x++) { $res.Add($out[$x]) }; $any = $true }
            $i = $j; continue
        }
        if ($out[$i].IndexOf('=') -gt 0 -and -not $t.StartsWith(';')) { $any = $true }
        $res.Add($out[$i]); $i++
    }
    if (-not $any) { Remove-Item -LiteralPath $Path; return }
    $txt = ($res -join "`r`n") -replace "(`r`n){3,}", "`r`n`r`n"
    if (-not $txt.EndsWith("`r`n")) { $txt += "`r`n" }
    Write-TextUtf8 $Path $txt
}

# ===== 기호 검사 =====
# 팩토리오 서식 태그 이름 ([untested]처럼 대괄호 안의 일반 글자는 기호로 보지 않음)
$RichTags = 'item|entity|technology|recipe|item-group|fluid|tile|virtual-signal|achievement|gps|special-item|armor|train|train-stop|shortcut|tooltip|space-location|planet|space-platform|quality|color|font|img'

# 문구 안의 기호(매개변수, 참조, 서식 태그, 줄바꿈)를 종류별로 셈. 순서와 태그 값은 보지 않음
function Get-Tokens([string]$Text) {
    $cnt = @{}
    $t = $Text
    $patterns = @(
        @('__plural_for_parameter__(\d+)__\{.*?\}__', 'plural'),   # 복수형 문법 (안쪽 내용은 언어마다 달라서 통째로 셈)
        @('__[A-Z_]*_(?:BEGIN|END)__', $null),            # __CONTROL_STYLE_BEGIN__ / __CONTROL_STYLE_END__
        @('__(?:[A-Z][A-Z_]*)__(?:\d+__)?[^\s_][^\s]*?__', $null),   # __ITEM__iron-plate__, __ALT_CONTROL__1__name__
        @('__[A-Z][A-Z_]*__', $null),                      # __CONTROL_STYLE_BEGIN__ 같은 단독 기호
        @('__\d+__', $null),                                # __1__
        @("\[(/?)($RichTags)(=[^\]]*)?\]", 'tag'),          # [item=...], [color=...], [/color]
        @('\\n', $null)                                     # 줄바꿈
    )
    foreach ($pt in $patterns) {
        foreach ($m in [regex]::Matches($t, $pt[0])) {
            $k = $m.Value
            if ($pt[1] -eq 'plural') { $k = "__plural_for_parameter__$($m.Groups[1].Value)__" }
            elseif ($pt[1] -eq 'tag') { $k = '[' + $m.Groups[1].Value + $m.Groups[2].Value + ']' }
            $cnt[$k] = [int]$cnt[$k] + 1
        }
        $t = [regex]::Replace($t, $pt[0], ' ')
    }
    return $cnt
}

# 원문과 번역의 기호 차이: 빠진 것, 추가된 것 (없으면 $null)
function Compare-Tokens([string]$En, [string]$Ko) {
    $a = Get-Tokens $En; $b = Get-Tokens $Ko
    $miss = New-Object System.Collections.Generic.List[string]
    $add = New-Object System.Collections.Generic.List[string]
    # 복수형 문법은 한국어에서 빼는 게 보통이라, 빠져도 문제로 보지 않음
    foreach ($k in $a.Keys) {
        if ($k -like '__plural_for_parameter__*') { continue }
        $d = $a[$k] - [int]$b[$k]; for ($i = 0; $i -lt $d; $i++) { $miss.Add($k) }
    }
    # 추가된 기호는 매개변수(__1__, 복수형)만 문제로 봄. 참조나 서식, 줄바꿈을 더 넣는 것은 괜찮음
    foreach ($k in $b.Keys) {
        if ($k -notmatch '^__(\d+|plural_for_parameter__\d+)__$') { continue }
        $d = $b[$k] - [int]$a[$k]; for ($i = 0; $i -lt $d; $i++) { $add.Add($k) }
    }
    if ($miss.Count -eq 0 -and $add.Count -eq 0) { return $null }
    return [pscustomobject]@{ Missing = $miss; Added = $add }
}

# 보충 모드 info.json: 기존 항목(제작자, 설명, 버전 등)은 유지하고 의존성만 갱신
# 개인용 번역 모드 썸네일 ("개인 한글", 144x144 PNG)
$PersonalThumb = @'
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
PlYN4owjAAAAAElFTkSuQmCC
'@

# 개인용 번역 모드에 thumbnail.png가 없으면 넣음 (직접 바꿔 넣은 것은 그대로)
function Add-PersonalThumb([string]$Supp) {
    if (-not $IsPersonal) { return }
    $tp = Join-Path $Supp 'thumbnail.png'
    if (Test-Path -LiteralPath $tp) { return }
    try { [IO.File]::WriteAllBytes($tp, [Convert]::FromBase64String(($PersonalThumb -replace '\s', ''))) } catch { }
}

function Update-SuppInfo([string]$Supp, [string]$KoDir, $ExtraDeps, $DropDeps = $null) {
    Add-PersonalThumb $Supp
    $infoPath = Join-Path $Supp 'info.json'
    # 의존성 자동 관리를 끈 작업 대상은 info.json을 건드리지 않음 (없을 때만 새로 만듦)
    $depOn = Test-TargetOpt '의존성'
    if (-not $depOn -and (Test-Path -LiteralPath $infoPath)) { return }
    $info = [ordered]@{
        name = $SuppName
        version = '1.0.0'
        title = $SuppTitle
        author = 'alstnrrj12'
        factorio_version = '2.1'
        description = 'SimpleKoreanLocale에서 누락되거나 업데이트를 따라가지 못한 번역, 오역 수정을 보충하는 한국어 번역 모드입니다.'
    }
    if ($IsCustom) { $info = [ordered]@{ name = $SuppName; version = '1.0.0'; title = $SuppTitle; factorio_version = '2.1' } }
    if ($IsPersonal) {
        # Windows 사용자 이름은 넣지 않음 (이 zip을 다른 사람에게 주거나 모드 포털에 올릴 수 있으므로)
        $info['author'] = 'Mod Translation Helper user'
        $info['description'] = '모드 번역 도우미로 직접 번역한 내용을 담는 개인용 한국어 번역 모드입니다. 다른 한국어 번역 모드보다 나중에 적용됩니다.'
    }
    $deps = New-Object System.Collections.Generic.List[string]
    $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    [void]$seen.Add($SuppName)
    if (Test-Path -LiteralPath $infoPath) {
        try {
            $old = (Read-TextUtf8 $infoPath) | ConvertFrom-Json
            foreach ($p in $old.PSObject.Properties) {
                if ($p.Name -eq 'dependencies' -or $p.Name -eq 'name') { continue }
                $info[$p.Name] = $p.Value
            }
            foreach ($d in @($old.dependencies)) {
                if ($d -eq $null) { continue }
                $ds = ([string]$d).Trim()
                $n = Get-DepName $ds
                if ($n -eq $null -or $seen.Add($n)) { $deps.Add($ds) }
            }
        } catch { Write-Host "  [경고] 기존 info.json을 읽지 못해 새로 만듭니다." -ForegroundColor Yellow }
    }
    if ($seen.Add('base')) { $deps.Insert(0, 'base') }
    if (-not $depOn) { $info['dependencies'] = $deps.ToArray(); Write-TextUtf8 $infoPath ($info | ConvertTo-Json); return }
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($f in (Get-ChildItem -LiteralPath $KoDir -Filter '*.cfg' -File)) { if (-not $f.BaseName.StartsWith('_')) { $names.Add((Get-CfgMod $f.BaseName)) } }
    foreach ($c in (Read-Cond $Supp 'ko')) { $names.Add($c.Mod) }
    # 이번 병합에서 번역이 모두 없어진 모드(DropDeps)의 숨김 선택 의존성 "(?) 모드"는 지움
    $keep = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($n in $names) { [void]$keep.Add($n) }
    foreach ($t in $ExtraDeps) { if ($t) { [void]$keep.Add($t) } }
    $drop = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($t in $DropDeps) { if ($t -and -not $keep.Contains($t)) { [void]$drop.Add($t) } }
    $dropped = New-Object System.Collections.Generic.List[string]
    for ($i = $deps.Count - 1; $i -ge 0; $i--) {
        $dm = [regex]::Match($deps[$i], '^\(\?\)\s*(\S+)$')
        if ($dm.Success -and $drop.Contains($dm.Groups[1].Value)) {
            $dropped.Add($dm.Groups[1].Value); [void]$seen.Remove($dm.Groups[1].Value); $deps.RemoveAt($i)
        }
    }
    if ($dropped.Count -gt 0) { Write-Host "  info.json에서 번역이 없어진 모드의 의존성을 지웠습니다: $(($dropped | Sort-Object) -join ', ')" }
    if ($IsPersonal) {
        # 한글화 보충과 SimpleKoreanLocale을 추천 모드로 표시 (두 모드보다 나중에 로드)
        $at = 1
        foreach ($n in @('SimpleKoreanLocale', $MainName)) { if ($seen.Add($n)) { $deps.Insert($at, "+ $n"); $at++ } }
    }
    foreach ($t in $ExtraDeps) { if ($t -and $seen.Add($t)) { $deps.Add("(?) $t") } }
    foreach ($n in ($names | Sort-Object -Unique)) {
        if ($seen.Add($n)) { $deps.Add("(?) $n") }
    }
    $info['dependencies'] = $deps.ToArray()
    Write-TextUtf8 $infoPath ($info | ConvertTo-Json)
}

# ===== 번역 파일 이름 (모드이름_버전.cfg) =====
# 파일 이름에서 모드 이름 (끝의 _버전을 뗌)
function Get-CfgMod([string]$BaseName) {
    $m = [regex]::Match($BaseName, '^(.+)_\d+\.\d+\.\d+$')
    if ($m.Success) { return $m.Groups[1].Value }
    return $BaseName
}

# 작업 중인 모드에서 그 모드의 번역 파일 찾기 (여러 개면 버전이 가장 높은 것, 없으면 $null)
function Find-SuppCfg([string]$KoDir, [string]$Mod) {
    if (-not (Test-Path -LiteralPath $KoDir)) { return $null }
    $best = $null; $bestVer = $null
    foreach ($f in (Get-ChildItem -LiteralPath $KoDir -Filter '*.cfg' -File)) {
        if ($f.BaseName.StartsWith('_')) { continue }
        if ((Get-CfgMod $f.BaseName) -cne $Mod) { continue }
        $v = '0.0.0'
        if ($f.BaseName.Length -gt $Mod.Length) { $v = $f.BaseName.Substring($Mod.Length + 1) }
        if ($best -eq $null -or (Compare-Ver $v $bestVer) -gt 0) { $best = $f.FullName; $bestVer = $v }
    }
    return $best
}

# 번역을 넣을 파일 경로: 설치된 버전을 알면 그 버전 이름으로 (기존 파일은 새 이름으로 옮김)
function Get-SuppCfgPath([string]$KoDir, [string]$Mod, [string]$Version) {
    $cur = Find-SuppCfg $KoDir $Mod
    # 직접 만든 번역 모드는 파일 이름을 바꾸지 않음 (새 모드는 모드이름.cfg)
    if (-not $Version -or $IsCustom) {
        if ($cur) { return $cur }
        return (Join-Path $KoDir ($Mod + '.cfg'))
    }
    $want = Join-Path $KoDir ('{0}_{1}.cfg' -f $Mod, $Version)
    if ($cur -and $cur -ne $want) { Move-Item -LiteralPath $cur -Destination $want }
    return $want
}

# cfg 글에서 [mod-name] 섹션만 읽어 Map(모드 -> 이름)에 넣음 (파일 전체를 풀지 않아 빠름)
function Add-ModNameEntries([string]$Text, $Map) {
    if ($Text.IndexOf('[mod-name]') -lt 0) { return }
    foreach ($m in [regex]::Matches($Text, '(?ms)^\[mod-name\][ \t]*\r?$(.*?)(?=^\[|\z)')) {
        foreach ($raw in ($m.Groups[1].Value -split "`r?`n")) {
            $line = $raw.Trim()
            if ($line.Length -eq 0 -or $line[0] -eq ';' -or $line[0] -eq '#') { continue }
            $eq = $line.IndexOf('=')
            if ($eq -le 0) { continue }
            $v = $line.Substring($eq + 1).Trim()
            if ($v.Length -gt 0) { $Map[$line.Substring(0, $eq).Trim()] = $v }
        }
    }
}

# ===== 모드 정보 =====
# mods 폴더와 팩토리오 공식 모드의 info.json(이름 -> Title, Version)과, 각 모드에 든 한국어 모드 이름 번역
$script:ModInfoCache = @{}
function Get-ModInfos([string]$ModsDir) {
    $ck = [string]$ModsDir
    if ($script:ModInfoCache.ContainsKey($ck)) { return $script:ModInfoCache[$ck] }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $infos = @{}
    $koNames = @{}   # 번역이 든 모드 -> (대상 모드 -> 한국어 이름)
    $items = New-Object System.Collections.Generic.List[object]
    $dataDir = $null
    try { $dataDir = Find-DataDir } catch { }
    if ($dataDir) { foreach ($i in (Get-ChildItem -LiteralPath $dataDir -Directory)) { $items.Add($i) } }
    if ($ModsDir -and (Test-Path -LiteralPath $ModsDir)) { foreach ($i in (Get-ChildItem -LiteralPath $ModsDir -Force)) { $items.Add($i) } }
    foreach ($item in $items) {
        try {
            $json = $null
            $kotexts = New-Object System.Collections.Generic.List[string]
            if ($item.PSIsContainer) {
                $ip = Join-Path $item.FullName 'info.json'
                if (Test-Path -LiteralPath $ip) {
                    $json = (Read-TextUtf8 $ip) | ConvertFrom-Json
                    $kd = Join-Path $item.FullName 'locale\ko'
                    if (Test-Path -LiteralPath $kd) {
                        foreach ($f in (Get-ChildItem -LiteralPath $kd -Filter '*.cfg' -File)) { $kotexts.Add((Read-TextUtf8 $f.FullName)) }
                    }
                }
            } elseif ($item.Extension -ieq '.zip') {
                $zip = [IO.Compression.ZipFile]::OpenRead($item.FullName)
                try {
                    $best = $null; $ie = $null
                    foreach ($e in $zip.Entries) {
                        $n = $e.FullName.Replace('\', '/')
                        if ($n -match '^(?:[^/]+/)?info\.json$' -and ($best -eq $null -or $n.Length -lt $best.Length)) { $best = $n; $ie = $e }
                    }
                    if ($ie -ne $null) {
                        $json = (Read-EntryText $ie) | ConvertFrom-Json
                        $pat = '^' + [regex]::Escape($best.Substring(0, $best.Length - 9)) + 'locale/ko/[^/]+\.cfg$'
                        foreach ($e in $zip.Entries) {
                            if ([regex]::IsMatch($e.FullName.Replace('\', '/'), $pat, [Text.RegularExpressions.RegexOptions]::IgnoreCase)) { $kotexts.Add((Read-EntryText $e)) }
                        }
                    }
                } finally { $zip.Dispose() }
            }
            if ($json -eq $null -or -not $json.name) { continue }
            $nm = [string]$json.name
            $ver = [string]$json.version
            if ($infos.ContainsKey($nm) -and (Compare-Ver $ver $infos[$nm].Version) -le 0) { continue }
            $t = [string]$json.title
            if (-not $t) { $t = $nm }
            $infos[$nm] = [pscustomobject]@{ Title = (Clean-Title $t.Trim()); Version = $ver }
            $kn = @{}
            foreach ($tx in $kotexts) { Add-ModNameEntries $tx $kn }
            $koNames[$nm] = $kn
        } catch { }
    }
    $r = [pscustomobject]@{ Infos = $infos; KoNames = $koNames }
    $script:ModInfoCache[$ck] = $r
    return $r
}

# 작업 중인 모드(개인용 번역, 한글화 보충)에 든 한국어 모드 이름 번역 (앞의 것이 우선)
function Get-WorkModNames {
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($n in @($PersonalName, $MainName)) {
        $kn = @{}
        $kd = Join-Path (Join-Path (Get-WorkDir) $n) 'locale\ko'
        if (Test-Path -LiteralPath $kd) {
            foreach ($f in (Get-ChildItem -LiteralPath $kd -Filter '*.cfg' -File)) { Add-ModNameEntries (Read-TextUtf8 $f.FullName) $kn }
        }
        $out.Add($kn)
    }
    return ,$out
}

# 목록에 쓸 이름: 한글이름(영문 제목). 순서: 개인용 번역 -> 한글화 보충 -> SimpleKoreanLocale -> 모드 자체 번역
function Get-KoModTitle($MI, $WorkNames, [string]$Mod) {
    $title = $MI.Infos[$Mod].Title
    $ko = $null
    foreach ($kn in $WorkNames) { if ($ko -eq $null -and $kn.ContainsKey($Mod)) { $ko = $kn[$Mod] } }
    foreach ($src in @('SimpleKoreanLocale', $Mod)) {
        if ($ko -eq $null -and $MI.KoNames.ContainsKey($src) -and $MI.KoNames[$src].ContainsKey($Mod)) { $ko = $MI.KoNames[$src][$Mod] }
    }
    if ($ko -eq $null) { return $title }
    $k = [regex]::Replace($ko, '\[/?[a-zA-Z\-]+(=[^\]]*)?\]', '').Replace('\n', ' ')
    $k = [regex]::Replace($k, '^[○●◎◇◆□■☆★\s]+', '').Trim()   # SimpleKoreanLocale의 목록 표시 기호
    if ($k.Length -eq 0 -or $k -ceq $title) { return $title }
    # 이미 "한글(English)" 형식이면 그대로
    if ($k.EndsWith(')') -and $k.Contains('(') -and $k -match '[A-Za-z]') { return $k }
    return "$k($title)"
}

# 보충 모드의 "번역된 모드 목록.txt" 새로 만들기
function Write-ModList([string]$Supp, [string]$KoDir, [string]$ModsDir) {
    $mi = Get-ModInfos $ModsDir
    $wn = Get-WorkModNames
    $rows = New-Object System.Collections.Generic.List[object]
    $totalKeys = 0
    # 조건부 번역은 해당 모드의 개수에 포함
    $condCnt = @{}
    $condFile = Join-Path $KoDir '_conditional.cfg'
    $condDate = $null
    if (Test-Path -LiteralPath $condFile) { $condDate = (Get-Item -LiteralPath $condFile).LastWriteTime }
    foreach ($c in (Read-Cond $Supp 'ko')) { $condCnt[$c.Mod] = [int]$condCnt[$c.Mod] + 1 }
    $info = @{}
    foreach ($f in (Get-ChildItem -LiteralPath $KoDir -Filter '*.cfg' -File)) {
        if ($f.BaseName.StartsWith('_')) { continue }
        $m = Get-CfgMod $f.BaseName
        $cnt = (Parse-Cfg (Read-TextUtf8 $f.FullName)).Count
        if ($info.ContainsKey($m)) {
            $info[$m].Count += $cnt
            if ($f.LastWriteTime -gt $info[$m].Date) { $info[$m].Date = $f.LastWriteTime }
        } else { $info[$m] = [pscustomobject]@{ Count = $cnt; Date = $f.LastWriteTime } }
    }
    foreach ($m in $condCnt.Keys) {
        if ($info.ContainsKey($m)) {
            $info[$m].Count += $condCnt[$m]
            if ($condDate -gt $info[$m].Date) { $info[$m].Date = $condDate }
        } else { $info[$m] = [pscustomobject]@{ Count = $condCnt[$m]; Date = $condDate } }
    }
    foreach ($n in ($info.Keys | Sort-Object)) {
        $cnt = $info[$n].Count
        $totalKeys += $cnt
        $title = '(설치되지 않음)'
        if ($mi.Infos.ContainsKey($n)) { $title = Get-KoModTitle $mi $wn $n }
        $rows.Add([pscustomobject]@{ Name = $n; Count = $cnt; Date = $info[$n].Date.ToString('yyyy-MM-dd'); Title = $title })
    }
    $w = 4
    foreach ($r in $rows) { if ($r.Name.Length -gt $w) { $w = $r.Name.Length } }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("$SuppTitle - 번역된 모드 목록`r`n")
    [void]$sb.Append(("갱신: {0} / 모드 {1}개 / 키 {2}개`r`n`r`n" -f (Get-Date -Format 'yyyy-MM-dd HH:mm'), $rows.Count, $totalKeys.ToString('N0')))
    [void]$sb.Append(("{0}  {1,7}  {2,-10}  {3}`r`n" -f '모드'.PadRight($w - 2), '키', '날짜', '이름'))
    foreach ($r in $rows) {
        [void]$sb.Append(("{0}  {1,6}개  {2}  {3}`r`n" -f $r.Name.PadRight($w), $r.Count, $r.Date, $r.Title))
    }
    Write-TextUtf8 (Join-Path $Supp '번역된 모드 목록.txt') $sb.ToString()
    Write-Host "번역된 모드 목록을 갱신했습니다. (모드 $($rows.Count)개)"
}

# ===== 체인지로그 =====
# 형식: https://lua-api.factorio.com/latest/auxiliary/changelog-format.html
# 도구는 자동 줄("Translation for mod '...' Added/Updated")만 다시 쓰고, 직접 적은 줄은 그대로 둠
$ClSep = '-' * 99
$ClAutoRe = '^    - Translation for mod ''.*'' (Added|Updated)( \(.*\))?$'
$ClNewCat = 'New Additions'
$ClUpdCat = 'Translation Updated/Fixed'
$OfficialTitles = @{ 'core' = 'Core'; 'base' = 'Base Mod'; 'space-age' = 'Space Age'; 'quality' = 'Quality'; 'elevated-rails' = 'Elevated Rails' }

# 제목 앞의 기호·이모지 떼기 (예: "○🌐Muluna" -> "Muluna")
function Clean-Title([string]$Title) {
    $c = [regex]::Replace([string]$Title, '^[^\p{L}\p{N}]+', '').Trim()
    if ($c.Length -eq 0) { return $Title }
    return $c
}

function Get-ClTitle($MI, [string]$Mod) {
    if ($OfficialTitles.ContainsKey($Mod)) { return $OfficialTitles[$Mod] }
    if ($MI -ne $null -and $MI.Infos.ContainsKey($Mod)) { return $MI.Infos[$Mod].Title }
    return $Mod
}

function Test-ClAuto([string]$Line) { return ($Line -match $ClAutoRe) }

# changelog.txt를 버전 항목별 줄 목록으로 나눔 (구분선 제외)
function Read-ClBlocks([string]$Path) {
    $blocks = New-Object System.Collections.Generic.List[object]
    if (-not (Test-Path -LiteralPath $Path)) { return ,$blocks }
    $cur = $null
    foreach ($line in ((Read-TextUtf8 $Path).TrimStart([char]0xFEFF) -split "`r?`n")) {
        if ($line -match '^-{20,}\s*$') {
            $cur = New-Object System.Collections.Generic.List[string]
            $blocks.Add($cur)
            continue
        }
        if ($cur -eq $null) {
            if ($line.Trim().Length -eq 0) { continue }
            $cur = New-Object System.Collections.Generic.List[string]
            $blocks.Add($cur)
        }
        $cur.Add($line)
    }
    return ,$blocks
}

# 버전 항목 풀기: Version, Date, Head(분류 앞의 다른 줄), Cats(Name, Entries; 항목은 줄 목록)
function Parse-ClBlock($Lines) {
    $b = [pscustomobject]@{
        Version = $null; Date = $null
        Head = (New-Object System.Collections.Generic.List[string])
        Cats = (New-Object System.Collections.Generic.List[object])
    }
    $cat = $null; $ent = $null
    foreach ($line in $Lines) {
        if ($line.Trim().Length -eq 0) { continue }
        if ($cat -eq $null -and $b.Version -eq $null -and $line -match '^Version:\s*(.*)$') { $b.Version = $Matches[1].Trim(); continue }
        if ($cat -eq $null -and $b.Date -eq $null -and $line -match '^Date:\s*(.*)$') { $b.Date = $Matches[1].Trim(); continue }
        if ($line -match '^  (\S.*?):\s*$') {
            $cat = [pscustomobject]@{ Name = $Matches[1]; Entries = (New-Object System.Collections.Generic.List[object]) }
            $b.Cats.Add($cat)
            $ent = $null
            continue
        }
        if ($cat -ne $null -and $line -match '^    - ') {
            $ent = New-Object System.Collections.Generic.List[string]
            $ent.Add($line.TrimEnd())
            $cat.Entries.Add($ent)
            continue
        }
        if ($ent -ne $null) { $ent.Add($line.TrimEnd()); continue }
        $b.Head.Add($line.TrimEnd())
    }
    return $b
}

function Format-ClBlock($B) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("Version: $($B.Version)`r`n")
    if ($B.Date) { [void]$sb.Append("Date: $($B.Date)`r`n") }
    foreach ($h in $B.Head) { [void]$sb.Append($h).Append("`r`n") }
    foreach ($c in $B.Cats) {
        if ($c.Entries.Count -eq 0) { continue }
        [void]$sb.Append("  $($c.Name):`r`n")
        foreach ($e in $c.Entries) { foreach ($l in $e) { [void]$sb.Append($l).Append("`r`n") } }
    }
    return $sb.ToString()
}

function Join-ClRaw($Lines) {
    $arr = New-Object System.Collections.Generic.List[string]
    foreach ($l in $Lines) { $arr.Add($l) }
    while ($arr.Count -gt 0 -and $arr[$arr.Count - 1].Trim().Length -eq 0) { $arr.RemoveAt($arr.Count - 1) }
    return (($arr -join "`r`n") + "`r`n")
}

# 전체 쓰기: Parsed[i]가 있으면 정리한 내용으로, 없으면 원래 줄 그대로
function Write-ClFile([string]$Path, $Blocks, $Parsed) {
    $sb = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $Blocks.Count; $i++) {
        [void]$sb.Append($ClSep).Append("`r`n")
        if ($Parsed[$i] -ne $null) { [void]$sb.Append((Format-ClBlock $Parsed[$i])) }
        else { [void]$sb.Append((Join-ClRaw $Blocks[$i])) }
    }
    Write-TextUtf8 $Path $sb.ToString()
}

function Format-ClAuto([string]$Title, [bool]$New, [int]$A, [int]$C, [int]$R = 0) {
    if ($New) {
        $n = $A + $C
        $u = 'strings'; if ($n -eq 1) { $u = 'string' }
        return ("    - Translation for mod '{0}' Added ({1} {2})" -f $Title, $n, $u)
    }
    $p = New-Object System.Collections.Generic.List[string]
    if ($A -gt 0) { $p.Add("$A added") }
    if ($C -gt 0) { $p.Add("$C fixed") }
    if ($R -gt 0) { $p.Add("$R removed") }
    return ("    - Translation for mod '{0}' Updated ({1})" -f $Title, ($p -join ', '))
}

# 자동 줄을 Rows(Mod, Title, New, A, C, R)로 바꿔 넣음 (R: 다른 번역 모드의 번역을 쓰도록 뺀 개수)
function Set-ClAuto($B, $Rows) {
    $newCat = $null; $updCat = $null
    foreach ($c in $B.Cats) {
        $keep = New-Object System.Collections.Generic.List[object]
        foreach ($e in $c.Entries) { if (-not (Test-ClAuto $e[0])) { $keep.Add($e) } }
        $c.Entries.Clear()
        foreach ($e in $keep) { $c.Entries.Add($e) }
        if ($newCat -eq $null -and $c.Name -ceq $ClNewCat) { $newCat = $c }
        if ($updCat -eq $null -and $c.Name -ceq $ClUpdCat) { $updCat = $c }
    }
    $hasNew = $false; $hasUpd = $false
    $tc = @{}
    foreach ($r in $Rows) {
        if ($r.New) { $hasNew = $true } else { $hasUpd = $true }
        $tc[$r.Title] = [int]$tc[$r.Title] + 1
    }
    if ($hasNew -and $newCat -eq $null) { $newCat = [pscustomobject]@{ Name = $ClNewCat; Entries = (New-Object System.Collections.Generic.List[object]) }; $B.Cats.Add($newCat) }
    if ($hasUpd -and $updCat -eq $null) { $updCat = [pscustomobject]@{ Name = $ClUpdCat; Entries = (New-Object System.Collections.Generic.List[object]) }; $B.Cats.Add($updCat) }
    # 자동 분류는 항상 맨 뒤에 New Additions -> Translation Updated/Fixed 순서로
    foreach ($ac in @($newCat, $updCat)) { if ($ac -ne $null) { [void]$B.Cats.Remove($ac); $B.Cats.Add($ac) } }
    foreach ($r in ($Rows | Sort-Object { $_.Title.ToLowerInvariant() })) {
        $t = $r.Title
        if ($tc[$t] -gt 1 -and $r.Mod) { $t = "$t ($($r.Mod))" }
        $ent = New-Object System.Collections.Generic.List[string]
        $ent.Add((Format-ClAuto $t $r.New $r.A $r.C ([int]$r.R)))
        if ($r.New) { $newCat.Entries.Add($ent) } else { $updCat.Entries.Add($ent) }
    }
}

# 자동 줄에서 개수 읽기 (내부 기록이 없을 때 이어서 세기 위해)
function Read-ClAutoCounts($B) {
    $out = @{}
    foreach ($c in $B.Cats) {
        foreach ($e in $c.Entries) {
            $m = [regex]::Match($e[0], '^    - Translation for mod ''(.*)'' (Added|Updated)(?: \((.*)\))?$')
            if (-not $m.Success) { continue }
            $o = [pscustomobject]@{ A = 0; C = 0; R = 0; New = ($m.Groups[2].Value -eq 'Added') }
            foreach ($part in $m.Groups[3].Value.Split(',')) {
                $pm = [regex]::Match($part.Trim(), '^(\d+) (strings?|added|fixed|removed)$')
                if (-not $pm.Success) { continue }
                if ($pm.Groups[2].Value -eq 'fixed') { $o.C += [int]$pm.Groups[1].Value }
                elseif ($pm.Groups[2].Value -eq 'removed') { $o.R += [int]$pm.Groups[1].Value }
                else { $o.A += [int]$pm.Groups[1].Value }
            }
            $out['=' + $m.Groups[1].Value] = $o
        }
    }
    return $out
}

# changelog.txt 갱신: 현재 버전 항목의 자동 줄을 다시 쓰고, 같은 버전 안에서는 개수를 누적
# Changes: 모드 -> Added, Changed, New.  Ensure: 현재 버전 항목이 없으면 빈 항목을 만듦
function Update-Changelog([string]$Supp, [string]$KoDir, $Changes, [string]$ModsDir, [bool]$Ensure) {
    $version = '1.0.0'
    try { $v = ((Read-TextUtf8 (Join-Path $Supp 'info.json')) | ConvertFrom-Json).version; if ($v) { $version = [string]$v } } catch { }
    $clPath = Join-Path $Supp 'changelog.txt'
    $statePath = Join-Path $ToolDir '.데이터\체인지로그.txt'
    if ($IsPersonal) { $statePath = Join-Path $ToolDir '.데이터\체인지로그_개인용.txt' }
    elseif ($IsCustom) { $statePath = Join-Path $ToolDir ('.데이터\체인지로그_' + $SuppName + '.txt') }

    # 상태: 현재 버전과 모드별 누적 개수 (C␟모드␟추가␟수정␟처음추가␟뺀 개수)
    $stVer = $null
    $cnt = [ordered]@{}
    if (Test-Path -LiteralPath $statePath) {
        foreach ($line in [IO.File]::ReadAllLines($statePath, [Text.Encoding]::UTF8)) {
            $p = $line.Split([char[]]@($US))
            if ($p[0] -ceq 'V' -and $p.Count -ge 2) { $stVer = $p[1] }
            elseif ($p[0] -ceq 'C' -and $p.Count -ge 4) {
                $cnt[$p[1]] = [pscustomobject]@{ A = [int]$p[2]; C = [int]$p[3]; New = ($p.Count -ge 5 -and $p[4] -eq '1'); R = $(if ($p.Count -ge 6) { [int]$p[5] } else { 0 }) }
            }
        }
    }
    $first = (-not (Test-Path -LiteralPath $clPath)) -and $stVer -eq $null
    if ($stVer -ne $version) { $cnt = [ordered]@{} }

    $blocks = Read-ClBlocks $clPath
    $parsed = New-Object System.Collections.Generic.List[object]
    foreach ($x in $blocks) { $parsed.Add($null) }
    $mi = $null
    if ($ModsDir) { $mi = Get-ModInfos $ModsDir }

    $curIdx = -1
    for ($i = 0; $i -lt $blocks.Count; $i++) {
        $pb = Parse-ClBlock $blocks[$i]
        if ($pb.Version -eq $version) { $curIdx = $i; $parsed[$i] = $pb; break }
    }

    # 체인지로그 자동 기입을 끈 작업 대상: 자동 줄은 쓰지 않고, 직접 적을 때(Ensure)만 버전 항목을 만듦
    if (-not (Test-TargetOpt '체인지로그')) {
        if ($curIdx -ge 0 -or -not $Ensure) { return }
        $blocks.Insert(0, (New-Object System.Collections.Generic.List[string]))
        $nbp = Parse-ClBlock @("Version: $version")
        $nbp.Date = Get-Date -Format 'yyyy-MM-dd'
        $parsed.Insert(0, $nbp)
        Write-ClFile $clPath $blocks $parsed
        return
    }

    # 내부 기록이 이 버전 것이 아니면, 이미 적힌 자동 줄의 개수에서 이어서 셈
    if ($stVer -ne $version -and $curIdx -ge 0) {
        $prev = Read-ClAutoCounts $parsed[$curIdx]
        foreach ($k in $prev.Keys) { $cnt[$k] = $prev[$k] }
    }

    if ($first) {
        # 처음: 지금 번역 모드에 있는 번역 전체를 "처음 추가"로 기록
        foreach ($f in (Get-ChildItem -LiteralPath $KoDir -Filter '*.cfg' -File)) {
            if ($f.BaseName.StartsWith('_')) { continue }
            $m = Get-CfgMod $f.BaseName
            if (-not $cnt.Contains($m)) { $cnt[$m] = [pscustomobject]@{ A = 0; C = 0; R = 0; New = $true } }
            $cnt[$m].A += (Parse-Cfg (Read-TextUtf8 $f.FullName)).Count
        }
    } elseif ($Changes -ne $null) {
        foreach ($m in $Changes.Keys) {
            $c = $Changes[$m]
            if ($c.Added -le 0 -and $c.Changed -le 0 -and [int]$c.Removed -le 0) { continue }
            if (-not $cnt.Contains($m)) { $cnt[$m] = [pscustomobject]@{ A = 0; C = 0; R = 0; New = $false } }
            if ($cnt[$m].PSObject.Properties['R'] -eq $null) { $cnt[$m] | Add-Member -NotePropertyName R -NotePropertyValue 0 }
            $cnt[$m].A += [int]$c.Added
            $cnt[$m].C += [int]$c.Changed
            $cnt[$m].R += [int]$c.Removed
            if ($c.New) { $cnt[$m].New = $true }
        }
    }

    $rows = New-Object System.Collections.Generic.List[object]
    $byTitle = @{}   # 자동 줄에서 읽은 개수("=제목")는 같은 제목의 모드와 합침
    foreach ($m in $cnt.Keys) {
        $c = $cnt[$m]
        $cR = [int]$c.R
        if ($c.A + $c.C + $cR -le 0) { continue }
        if ($m.StartsWith('=')) { $r = [pscustomobject]@{ Mod = $null; Title = $m.Substring(1); New = $c.New; A = $c.A; C = $c.C; R = $cR } }
        else { $r = [pscustomobject]@{ Mod = $m; Title = (Get-ClTitle $mi $m); New = $c.New; A = $c.A; C = $c.C; R = $cR } }
        $o = $null
        if ($byTitle.ContainsKey($r.Title)) { $o = $byTitle[$r.Title] }
        if ($o -ne $null -and ($o.Mod -eq $null -or $r.Mod -eq $null)) {
            $o.A += $r.A; $o.C += $r.C; $o.R += $r.R
            if ($r.New) { $o.New = $true }
            if ($o.Mod -eq $null) { $o.Mod = $r.Mod }
            continue
        }
        $byTitle[$r.Title] = $r
        $rows.Add($r)
    }
    $hasNews = ($Changes -ne $null -and $Changes.Count -gt 0) -or $first

    if ($curIdx -lt 0) {
        if ($rows.Count -eq 0 -and -not $Ensure) { return }
        $nb = New-Object System.Collections.Generic.List[string]
        $blocks.Insert(0, $nb); $parsed.Insert(0, (Parse-ClBlock @("Version: $version")))
        $curIdx = 0
        $hasNews = $true
    }
    $cur = $parsed[$curIdx]
    if ($cur -eq $null) { $cur = Parse-ClBlock $blocks[$curIdx]; $parsed[$curIdx] = $cur }
    Set-ClAuto $cur $rows
    if ($hasNews -or -not $cur.Date) { $cur.Date = Get-Date -Format 'yyyy-MM-dd' }
    Write-ClFile $clPath $blocks $parsed

    # 상태 저장
    $st = New-Object System.Text.StringBuilder
    [void]$st.Append('V').Append($US).Append($version).Append("`r`n")
    foreach ($m in $cnt.Keys) {
        $c = $cnt[$m]
        $nf = '0'; if ($c.New) { $nf = '1' }
        [void]$st.Append('C').Append($US).Append($m).Append($US).Append([int]$c.A).Append($US).Append([int]$c.C).Append($US).Append($nf).Append($US).Append([int]$c.R).Append("`r`n")
    }
    $dir = Split-Path -Parent $statePath
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    Write-TextUtf8 $statePath $st.ToString()
    if ($hasNews) { Write-Host "체인지로그를 갱신했습니다. (버전 $version)" }
}

# changelog.txt 형식 검사 (공식 규칙). 문제 목록을 돌려줌
function Test-Changelog([string]$Path) {
    $errs = New-Object System.Collections.Generic.List[string]
    $lines = (Read-TextUtf8 $Path).TrimStart([char]0xFEFF) -split "`r?`n"
    $vers = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $dups = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $inSec = $false; $afterSep = $false; $hasDate = $false; $cat = $null; $inEntry = $false; $badStart = $false
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $l = $lines[$i]; $no = $i + 1
        if ($i -eq $lines.Count - 1 -and $l -eq '') { break }
        if ($l.Contains("`t")) { $errs.Add("${no}번째 줄: 탭 문자가 있습니다. 공백으로 바꾸세요."); continue }
        if ($l.Length -gt 0 -and $l.TrimEnd().Length -ne $l.Length) { $errs.Add("${no}번째 줄: 줄 끝에 공백이 있습니다."); continue }
        if ($l -match '^-+$' -and $l.Length -ge 20) {
            if ($l.Length -ne 99) { $errs.Add("${no}번째 줄: 구분선은 대시(-) 99개여야 합니다. (지금 $($l.Length)개)") }
            $inSec = $true; $afterSep = $true; $hasDate = $false; $cat = $null; $inEntry = $false; $dups.Clear()
            continue
        }
        if ($afterSep) {
            $afterSep = $false
            $vm = [regex]::Match($l, '^Version: (\d+)\.(\d+)\.(\d+)$')
            if (-not $vm.Success) { $errs.Add("${no}번째 줄: 구분선 바로 다음 줄은 'Version: 1.0.0' 형식이어야 합니다."); continue }
            $nums = @([int]$vm.Groups[1].Value, [int]$vm.Groups[2].Value, [int]$vm.Groups[3].Value)
            if (($nums | Where-Object { $_ -gt 65535 }).Count -gt 0 -or ($nums[0] + $nums[1] + $nums[2]) -eq 0) { $errs.Add("${no}번째 줄: 버전 숫자는 0~65535이고 0.0.0은 쓸 수 없습니다.") }
            $v = '{0}.{1}.{2}' -f $nums[0], $nums[1], $nums[2]
            if (-not $vers.Add($v)) { $errs.Add("${no}번째 줄: 같은 버전($v) 항목이 두 번 있습니다.") }
            continue
        }
        if ($l.Trim().Length -eq 0) { continue }
        if (-not $inSec) {
            if (-not $badStart) { $errs.Add("${no}번째 줄: 파일은 구분선(대시 99개)으로 시작해야 합니다."); $badStart = $true }
            continue
        }
        if ($l -match '^Date: ') {
            if ($hasDate -or $cat -ne $null) { $errs.Add("${no}번째 줄: Date 줄은 버전 항목마다 하나만, 분류보다 앞에 있어야 합니다.") }
            $hasDate = $true
            continue
        }
        if ($l -match '^  [^ ].*:$') { $cat = $l.Trim(); $inEntry = $false; continue }
        if ($l -match '^    - \S') {
            if ($cat -eq $null) { $errs.Add("${no}번째 줄: 항목 앞에 분류 줄(공백 2칸 + 이름 + 콜론)이 있어야 합니다.") }
            elseif (-not $dups.Add($cat + $US + $l.Substring(6))) { $errs.Add("${no}번째 줄: 같은 분류에 똑같은 항목이 있습니다.") }
            $inEntry = $true
            continue
        }
        if ($l -match '^      \S') {
            if (-not $inEntry) { $errs.Add("${no}번째 줄: 이어지는 줄(공백 6칸) 앞에 항목이 없습니다.") }
            elseif (-not $dups.Add($cat + $US + $l.Substring(6))) { $errs.Add("${no}번째 줄: 같은 분류에 똑같은 줄이 있습니다.") }
            continue
        }
        $errs.Add("${no}번째 줄: 형식을 알 수 없는 줄입니다. (분류는 공백 2칸, 항목은 공백 4칸 + '- ', 이어지는 줄은 공백 6칸)")
    }
    return ,$errs
}

# 메뉴 4-2: 현재 버전 항목에 직접 적는 항목 추가/지우기
function Invoke-ChangelogEntry {
    $supp = Join-Path (Get-WorkDir) $SuppName
    $infoPath = Join-Path $supp 'info.json'
    if (-not (Test-Path -LiteralPath $infoPath)) { throw "작업 중인 모드가 없습니다: $supp`n먼저 번역을 병합하세요." }
    $koDir = Join-Path $supp 'locale\ko'
    $modsDir = $null
    try { $modsDir = Find-ModsDir '' } catch { }
    $version = [string]((Read-TextUtf8 $infoPath) | ConvertFrom-Json).version
    Update-Changelog $supp $koDir $null $modsDir $true

    $clPath = Join-Path $supp 'changelog.txt'
    $saved = 0
    while ($true) {
        $blocks = Read-ClBlocks $clPath
        $parsed = New-Object System.Collections.Generic.List[object]
        $idx = -1
        for ($i = 0; $i -lt $blocks.Count; $i++) {
            $parsed.Add($null)
            if ($idx -lt 0 -and (Parse-ClBlock $blocks[$i]).Version -eq $version) { $idx = $i }
        }
        if ($idx -lt 0) { throw "changelog.txt에서 $version 버전 항목을 찾지 못했습니다." }
        $pb = Parse-ClBlock $blocks[$idx]
        $parsed[$idx] = $pb

        $manual = New-Object System.Collections.Generic.List[object]
        $autoCnt = 0
        foreach ($c in $pb.Cats) {
            foreach ($e in $c.Entries) {
                if (Test-ClAuto $e[0]) { $autoCnt++ } else { $manual.Add([pscustomobject]@{ Cat = $c; Entry = $e }) }
            }
        }
        Write-Host ''
        Write-Host "체인지로그: $SuppTitle $version"
        if ($manual.Count -eq 0) { Write-Host '  직접 적은 항목: 없음' }
        else {
            Write-Host '  직접 적은 항목:'
            for ($i = 0; $i -lt $manual.Count; $i++) {
                $e = $manual[$i].Entry
                Write-Host ("   {0,2}  [{1}] {2}" -f ($i + 1), $manual[$i].Cat.Name, $e[0].Substring(6))
                for ($k = 1; $k -lt $e.Count; $k++) { Write-Host ("        {0}" -f $e[$k].Trim()) }
            }
        }
        if ($autoCnt -gt 0) { Write-Host "  (모드별 번역 변경 사항 ${autoCnt}줄은 병합할 때 도구가 자동으로 씁니다)" -ForegroundColor DarkGray }
        Write-Host ''
        Write-Opt '  1  항목 추가'
        Write-Opt '  2  항목 지우기'
        $a = ([string](Read-Host '번호를 고르세요 (Enter: 1, 그 외: 끝내기)')).Trim()
        $done = $false
        if ($a -eq '' -or $a -eq '1') {
            $catName = ([string](Read-Host '분류 (Enter: Changes)')).Trim().TrimEnd(':').Trim()
            if ($catName -eq '') { $catName = 'Changes' }
            $text = ([string](Read-Host '내용 (Enter: 취소)')).Replace("`t", ' ').Trim()
            if ($text -eq '') { Write-Host '추가하지 않았습니다.' }
            else {
                $line = "    - $text"
                $cat = $null
                foreach ($c in $pb.Cats) { if ($cat -eq $null -and $c.Name -ceq $catName) { $cat = $c } }
                $dup = $false
                if ($cat -ne $null) { foreach ($e in $cat.Entries) { if ($e[0] -ceq $line) { $dup = $true } } }
                if ($dup) { Write-Host '이미 같은 항목이 있습니다.' -ForegroundColor Yellow }
                else {
                    if ($cat -eq $null) {
                        $cat = [pscustomobject]@{ Name = $catName; Entries = (New-Object System.Collections.Generic.List[object]) }
                        # 직접 만든 분류는 자동 분류보다 앞에
                        $at = $pb.Cats.Count
                        for ($i = $pb.Cats.Count - 1; $i -ge 0; $i--) { if ($pb.Cats[$i].Name -ceq $ClNewCat -or $pb.Cats[$i].Name -ceq $ClUpdCat) { $at = $i } }
                        $pb.Cats.Insert($at, $cat)
                    }
                    $ent = New-Object System.Collections.Generic.List[string]
                    $ent.Add($line)
                    $cat.Entries.Add($ent)
                    $done = $true
                    Write-Host "추가했습니다: [$catName] $text"
                }
            }
        } elseif ($a -eq '2') {
            if ($manual.Count -eq 0) { Write-Host '지울 항목이 없습니다.' }
            else {
                $sel = ([string](Read-Host '지울 번호 (Enter: 취소)')).Trim()
                $n = 0
                if (-not [int]::TryParse($sel, [ref]$n) -or $n -lt 1 -or $n -gt $manual.Count) { Write-Host '지우지 않았습니다.' }
                else {
                    $t = $manual[$n - 1]
                    [void]$t.Cat.Entries.Remove($t.Entry)
                    $done = $true
                    Write-Host "지웠습니다: [$($t.Cat.Name)] $($t.Entry[0].Substring(6))"
                }
            }
        } else { break }
        if ($done) {
            $pb.Date = Get-Date -Format 'yyyy-MM-dd'
            Write-ClFile $clPath $blocks $parsed
            $saved++
        }
        $more = ([string](Read-Host '더 추가하거나 지울까요? (Y/N, Enter: N)')).Trim()
        if ($more -notmatch '^(y|yes|ㅛ)$') { break }
    }
    if ($saved -gt 0) { Write-Host '게임과 모드 포털에 반영하려면 3(모드 파일 만들기)을 실행하세요.' }
    else { Write-Host '바뀐 것이 없습니다.' }
}

# 번역을 넣기 전에 작업 중인 모드를 보관\번역 모드 백업에 복사하고, 오래된 백업은 설정한 개수만 남김
function Backup-Supp([string]$Supp) {
    if (-not (Test-Path -LiteralPath $Supp)) { return }
    $bkRoot = Join-Path $ToolDir '보관\번역 모드 백업'
    if (-not (Test-Path -LiteralPath $bkRoot)) { New-Item -ItemType Directory -Path $bkRoot -Force | Out-Null }
    $bk = Join-Path $bkRoot ($SuppName + '_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
    Copy-Item -LiteralPath $Supp -Destination $bk -Recurse
    Write-Host "작업 중인 모드를 백업했습니다: $bk"

    $keep = Get-BackupKeep
    if ($keep -le 0) { return }
    # 이 번역 모드의 백업
    $re = '^' + [regex]::Escape($SuppName) + '_\d{8}_\d{6}$'
    $mine = New-Object System.Collections.Generic.List[object]
    foreach ($d in (Get-ChildItem -LiteralPath $bkRoot -Directory)) {
        if ($d.Name -match $re) { $mine.Add($d) }
    }
    if ($mine.Count -le $keep) { return }
    $old = @($mine | Sort-Object { $_.Name.Substring($_.Name.Length - 15) } -Descending | Select-Object -Skip $keep)
    $n = 0
    foreach ($d in $old) {
        try { [IO.Directory]::Delete($d.FullName, $true); $n++ }
        catch { Write-Host "  [경고] 오래된 백업을 지우지 못했습니다: $($d.Name)" -ForegroundColor Yellow }
    }
    if ($n -gt 0) { Write-Host "오래된 백업 ${n}개를 지웠습니다. (최근 ${keep}개만 남김, 바꾸려면 메뉴 6)" }
}

function Get-BackupKeep { return (Get-KeepCount (Load-Settings) '백업개수') }

# 보관 개수 설정 값 (잘못된 값이면 기본값)
function Get-KeepCount($Set, [string]$Key) {
    $def = 10; if ($Key -eq '백업개수') { $def = 5 }
    $v = 0
    if ([int]::TryParse([string]$Set[$Key], [ref]$v) -and $v -ge 0) { return $v }
    return $def
}

# 보관\이전 추출 결과, 보관\병합한 번역에서 최근 것만 남기고 지움
function Prune-Archive([string]$Dir, [string]$Key) {
    $keep = Get-KeepCount (Load-Settings) $Key
    if ($keep -le 0 -or -not (Test-Path -LiteralPath $Dir)) { return }
    $list = @(Get-ChildItem -LiteralPath $Dir -Directory | Where-Object { $_.Name -match '^untranslated_\d{8}_\d{6}$' } | Sort-Object Name -Descending)
    if ($list.Count -le $keep) { return }
    $n = 0
    foreach ($d in ($list | Select-Object -Skip $keep)) {
        try { [IO.Directory]::Delete($d.FullName, $true); $n++ }
        catch { Write-Host "  [경고] 오래된 폴더를 지우지 못했습니다: $($d.Name)" -ForegroundColor Yellow }
    }
    if ($n -gt 0) { Write-Host "$(Split-Path -Leaf $Dir)에서 오래된 폴더 ${n}개를 지웠습니다. (최근 ${keep}개만 남김, 바꾸려면 메뉴 6)" }
}

function Get-TargetName([string]$FileBase) {
    $b = $FileBase.TrimStart('_')
    $s = $b -replace '_\d+(\.\d+)*$', ''
    if ($s.Length -gt 0) { return $s }
    if ($b.Length -gt 0) { return $b }
    return $FileBase
}

# 번역 모드(폴더/zip)에서 info.json과 locale/ko 파일 읽기
function Read-SourceMod([string]$Path) {
    $files = New-Object System.Collections.Generic.List[object]
    $infoText = $null
    if (Test-Path -LiteralPath $Path -PathType Container) {
        $ip = Join-Path $Path 'info.json'
        if (Test-Path -LiteralPath $ip) { $infoText = Read-TextUtf8 $ip }
        $kd = Join-Path $Path 'locale\ko'
        if (Test-Path -LiteralPath $kd) {
            foreach ($f in (Get-ChildItem -LiteralPath $kd -Filter '*.cfg' -File | Sort-Object Name)) {
                $files.Add([pscustomobject]@{ File = $f.BaseName; Text = (Read-TextUtf8 $f.FullName) })
            }
        }
    } else {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [IO.Compression.ZipFile]::OpenRead($Path)
        try {
            $best = $null; $infoEntry = $null
            foreach ($e in $zip.Entries) {
                $n = $e.FullName.Replace('\', '/')
                if ($n -match '^(?:[^/]+/)?info\.json$' -and ($best -eq $null -or $n.Length -lt $best.Length)) { $best = $n; $infoEntry = $e }
            }
            if ($infoEntry -ne $null) {
                $infoText = Read-EntryText $infoEntry
                $prefix = $best.Substring(0, $best.Length - 'info.json'.Length)
                $pat = '^' + [regex]::Escape($prefix) + 'locale/ko/([^/]+)\.cfg$'
                $tmp = New-Object System.Collections.Generic.List[object]
                foreach ($e in $zip.Entries) {
                    $mt = [regex]::Match($e.FullName.Replace('\', '/'), $pat, [Text.RegularExpressions.RegexOptions]::IgnoreCase)
                    if ($mt.Success) { $tmp.Add([pscustomobject]@{ File = $mt.Groups[1].Value; Text = (Read-EntryText $e) }) }
                }
                foreach ($x in ($tmp | Sort-Object File)) { $files.Add($x) }
            }
        } finally { $zip.Dispose() }
    }
    if ($infoText -eq $null) { return $null }
    return [pscustomobject]@{ Info = ($infoText | ConvertFrom-Json); Files = $files }
}

function Find-ModsDir([string]$Near) {
    if ($Near) {
        $parent = Split-Path -Parent $Near
        if ($parent -and (Test-Path -LiteralPath (Join-Path $parent 'mod-list.json'))) { return $parent }
    }
    $metaPath = Join-Path $ToolDir 'untranslated\.병합정보.txt'
    if (Test-Path -LiteralPath $metaPath) {
        foreach ($line in [IO.File]::ReadAllLines($metaPath, [Text.Encoding]::UTF8)) {
            $p = $line.Split([char[]]@($US), 2)
            if ($p[0] -ceq 'M' -and $p.Count -ge 2 -and (Test-Path -LiteralPath $p[1])) { return $p[1] }
        }
    }
    $def = Join-Path $env:APPDATA 'Factorio\mods'
    if (Test-Path -LiteralPath (Join-Path $def 'mod-list.json')) { return $def }
    throw "mods 폴더를 찾지 못했습니다. 먼저 1(추출)을 한 번 실행해 주세요."
}

# 가져오기용: mods 폴더(꺼 둔 모드 포함)와 공식 모드의 영어 원문, 지금 적용되는 한국어 번역 읽기
# Exclude: 읽지 않을 모드 (가져오는 번역 모드, 번역을 넣을 모드)
function Get-LocaleIndex([string]$ModsDir, $Exclude) {
    Write-Host '모드 파일 확인 중...'
    $all = Get-ModSources $ModsDir
    foreach ($on in $OverlayNames) {
        $wp = Join-Path (Get-WorkDir) $on
        if (Test-Path -LiteralPath (Join-Path $wp 'info.json')) {
            $wm = Read-DirMod $wp
            if ($wm -ne $null) { $all[$on] = $wm }
        }
    }
    $official = New-Object System.Collections.Generic.List[object]
    $gameData = Find-DataDir
    if ($gameData) {
        foreach ($on in @('core', 'base', 'elevated-rails', 'quality', 'recycler', 'space-age')) {
            $op = Join-Path $gameData $on
            if (-not (Test-Path -LiteralPath (Join-Path $op 'locale'))) { continue }
            try {
                $om = Read-DirMod $op
                if ($om -eq $null) { $om = [pscustomobject]@{ Name = $on; Version = ''; Path = $op; IsZip = $false; Prefix = ''; Title = $on; Description = ''; Deps = @(); IsOfficial = $true } }
                $om.IsOfficial = $true
                $official.Add($om)
                $all[$om.Name] = $om
            } catch { }
        }
    } else {
        Write-Host '  [경고] 팩토리오 설치 폴더를 찾지 못해 기본 게임 문구를 바꾸는 키는 확인하지 않습니다.' -ForegroundColor Yellow
    }
    foreach ($x in $Exclude) { if ($x -and $all.ContainsKey($x)) { $all.Remove($x) } }

    # 기본 게임을 먼저, 보충 모드는 마지막에 읽어서 실제로 적용되는 번역이 남게 함
    $order = New-Object System.Collections.Generic.List[object]
    foreach ($x in $official) { if ($all.ContainsKey($x.Name)) { $order.Add($x) } }
    foreach ($x in ($all.Values | Where-Object { -not $_.IsOfficial -and $OverlayNames -notcontains $_.Name } | Sort-Object Name)) { $order.Add($x) }
    foreach ($on in $OverlayNames) { if ($all.ContainsKey($on)) { $order.Add($all[$on]) } }

    $enSrc = New-Object 'System.Collections.Generic.Dictionary[string,object]'   # 키 -> 그 키를 가진 모드들의 영어 원문
    $koAll = New-Object 'System.Collections.Generic.Dictionary[string,string]'   # 키 -> 지금 적용되는 한국어
    $koAttr = New-Object 'System.Collections.Generic.Dictionary[string,string]'  # "모드␟키" -> 그 모드용 파일에 든 한국어
    $condVal = New-Object 'System.Collections.Generic.Dictionary[string,string]' # "모드␟키" -> 보충 모드의 조건부 번역
    $i = 0
    foreach ($mod in $order) {
        $i++
        Write-Host ("  ({0}/{1}) {2}" -f $i, $order.Count, $mod.Name)
        try {
            $enFiles = Get-LocaleFiles $mod 'en'
            $koFiles = Get-LocaleFiles $mod 'ko'
        } catch {
            Write-Host "    [경고] 번역 파일 읽기 실패: $($_.Exception.Message)" -ForegroundColor Yellow
            continue
        }
        $isOverlay = ($OverlayNames -contains $mod.Name)
        if (-not $isOverlay -and $enFiles.Count -gt 0) {
            $byKey = New-Object 'System.Collections.Generic.Dictionary[string,string]'
            foreach ($f in $enFiles) { foreach ($e in (Parse-Cfg $f.Text)) { $byKey[$e.FullKey] = $e.Value } }
            foreach ($kv in $byKey.GetEnumerator()) {
                if (-not $enSrc.ContainsKey($kv.Key)) { $enSrc[$kv.Key] = New-Object System.Collections.Generic.List[object] }
                $enSrc[$kv.Key].Add([pscustomobject]@{ Mod = $mod.Name; Value = $kv.Value })
            }
        }
        foreach ($f in $koFiles) {
            if ($isOverlay -and $f.File -eq '_conditional') {
                foreach ($e in (Parse-Cfg $f.Text)) {
                    $cp = $e.Key.Split(':')
                    if ($cp.Count -ge 3) { $condVal[$cp[0] + $US + $cp[1] + '.' + ($cp[2..($cp.Count - 1)] -join ':')] = $e.Value }
                }
                continue
            }
            $tm = Get-ModFromFile $f.File $all
            if ($tm -eq $null -and -not $isOverlay -and $enFiles.Count -gt 0) { $tm = $mod.Name }
            foreach ($e in (Parse-Cfg $f.Text)) {
                $koAll[$e.FullKey] = $e.Value
                if ($tm -ne $null) { $koAttr[$tm + $US + $e.FullKey] = $e.Value }
            }
        }
    }

    # Get-Overlap에서 쓰는 정보
    $script:depOf = @{}
    foreach ($dm in $all.Values) { $script:depOf[$dm.Name] = $dm }
    $script:closure = @{}
    $script:enSrc = $enSrc
    $script:protoOwners = @{}
    foreach ($kv in $enSrc.GetEnumerator()) {
        $pn = Get-ProtoName $kv.Key
        if ($pn -eq $null) { continue }
        if (-not $script:protoOwners.ContainsKey($pn)) { $script:protoOwners[$pn] = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase) }
        foreach ($x in $kv.Value) { [void]$script:protoOwners[$pn].Add($x.Mod) }
    }
    return [pscustomobject]@{ All = $all; En = $enSrc; Ko = $koAll; KoAttr = $koAttr; Cond = $condVal }
}

function Invoke-Import([string]$SrcPath) {
    Write-Host "가져오기: $SrcPath"
    $src = Read-SourceMod $SrcPath
    if ($src -eq $null) { throw "번역 모드로 보이지 않습니다 (info.json 없음): $SrcPath" }
    $srcName = [string]$src.Info.name
    if ($srcName -ieq $MainName -or $srcName -ieq $PersonalName) { throw "보충 모드 자신은 가져올 수 없습니다." }
    Set-TargetMod ''
    if ($srcName -ieq $SuppName) { throw "작업 대상인 번역 모드 자신은 가져올 수 없습니다." }
    if ($src.Files.Count -eq 0) { throw "locale\ko 안에 번역 파일(.cfg)이 없습니다: $SrcPath" }
    Write-Host "번역 모드: $srcName ($($src.Info.version)), 파일 $($src.Files.Count)개"

    $modsDir = Find-ModsDir $SrcPath
    $script:LastModsDir = $modsDir
    Set-TargetMod $modsDir
    if ($IsPersonal -or $IsCustom) { Write-Host "작업 대상에 넣습니다: $SuppTitle" }
    $condOn = Test-TargetOpt '조건부'
    $supp = Join-Path (Get-WorkDir) $SuppName
    $koDir = Join-Path $supp 'locale\ko'

    $idx = Get-LocaleIndex $modsDir @($srcName, $SuppName)
    Write-Host ''

    # 대상 모드별로 묶기: 파일 이름을 설치된 모드 이름과 먼저 맞춰 봄 (예: Moshine_1.2.13.cfg -> Moshine)
    $byTarget = [ordered]@{}
    $total = 0
    foreach ($f in $src.Files) {
        $target = Get-ModFromFile $f.File $idx.All
        if ($target -eq $null) { $target = Get-TargetName $f.File }
        if (-not $byTarget.Contains($target)) { $byTarget[$target] = New-Object System.Collections.Generic.List[object] }
        foreach ($e in (Parse-Cfg $f.Text)) { $byTarget[$target].Add($e); $total++ }
    }
    if ($total -eq 0) { throw "가져올 번역 키가 없습니다." }

    # 분류: 조건부(P) / 주의(W) / 일반, 그리고 이미 다른 번역이 있는지
    $items = New-Object System.Collections.Generic.List[object]
    $diffs = New-Object System.Collections.Generic.List[object]
    $same = 0; $unknown = 0
    foreach ($t in $byTarget.Keys) {
        $known = $idx.All.ContainsKey($t)
        foreach ($e in $byTarget[$t]) {
            $fk = $e.FullKey
            $ov = $null; $en = $null
            if ($known -and $t -ne 'core' -and $t -ne 'base' -and $idx.En.ContainsKey($fk)) {
                foreach ($x in $idx.En[$fk]) { if ($x.Mod -eq $t) { $en = $x.Value } }
                if ($en -ne $null) { $ov = Get-Overlap $t $fk $en }
                else {
                    # 이 모드의 원문에는 없는 키: 다른 출처의 문구를 이 모드용으로 번역한 것
                    $from = New-Object System.Collections.Generic.List[string]
                    foreach ($x in $idx.En[$fk]) { if (-not $from.Contains($x.Mod)) { $from.Add($x.Mod) } }
                    $k = 'W'; if ((Get-ProtoName $fk) -ne $null) { $k = 'P' }
                    $ov = [pscustomobject]@{ Kind = $k; From = ($from -join ', ') }
                    $en = $idx.En[$fk][$idx.En[$fk].Count - 1].Value
                }
            }
            $cur = $null
            if ($ov -ne $null) {
                $ck = $t + $US + $fk
                if ($idx.Cond.ContainsKey($ck)) { $cur = $idx.Cond[$ck] }
                elseif ($idx.KoAttr.ContainsKey($ck)) { $cur = $idx.KoAttr[$ck] }
                elseif ($ov.Kind -eq 'W' -and $idx.Ko.ContainsKey($fk)) { $cur = $idx.Ko[$fk] }
            } elseif ($idx.Ko.ContainsKey($fk)) { $cur = $idx.Ko[$fk] }
            if ($cur -ne $null -and $cur -ceq $e.Value) { $same++; continue }
            $it = [pscustomobject]@{ Mod = $t; E = $e; Ov = $ov; En = $en; Diff = ($cur -ne $null) }
            $items.Add($it)
            if (-not $known) { $unknown++ }
            if ($it.Diff) { $diffs.Add([pscustomobject]@{ Mod = $t; FullKey = $fk; Cur = $cur; New = $e.Value }) }
        }
    }
    if ($same -gt 0) { Write-Host "이미 같은 번역이 있는 문구 ${same}개는 뺍니다." }

    # 다른 번역이 이미 있는 문구: 뺄지 덮어쓸지
    $diffSkipped = 0
    if ($diffs.Count -gt 0) {
        $cmpRoot = Join-Path $ToolDir '보관\가져오기 비교'
        if (-not (Test-Path -LiteralPath $cmpRoot)) { New-Item -ItemType Directory -Path $cmpRoot -Force | Out-Null }
        $cmpPath = Join-Path $cmpRoot ('가져오기_겹침_' + $srcName + '_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.txt')
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append("가져오기 비교: $srcName -> $SuppTitle ($(Get-Date -Format 'yyyy-MM-dd HH:mm'))`r`n")
        [void]$sb.Append("이미 다른 번역(SimpleKoreanLocale, 한글화 보충, 모드 자체 번역 등)이 있는 문구 $($diffs.Count)개`r`n")
        foreach ($d in $diffs) {
            [void]$sb.Append("`r`n[$($d.Mod)] $($d.FullKey)`r`n")
            [void]$sb.Append("  지금:   $($d.Cur)`r`n")
            [void]$sb.Append("  가져옴: $($d.New)`r`n")
        }
        Write-TextUtf8 $cmpPath $sb.ToString()
        Write-Host ''
        Write-Host "[겹침] 이미 다른 번역이 있는 문구 $($diffs.Count)개" -ForegroundColor Yellow
        Write-Host "  비교 목록: $cmpPath"
        Write-Opt '  1  빼고 가져오기 (지금 게임에 보이는 번역을 그대로 둠)'
        Write-Opt '  2  가져온 번역으로 덮어쓰기'
        Write-Opt '  3  취소'
        $c = ([string](Read-Wait '번호를 고르세요 (Enter: 1)')).Trim()
        if ($c -eq '3') { Write-Host '가져오기를 취소했습니다. 아무것도 바뀌지 않았습니다.'; return }
        if ($c -ne '2') {
            $keep = New-Object System.Collections.Generic.List[object]
            foreach ($it in $items) { if ($it.Diff) { $diffSkipped++ } else { $keep.Add($it) } }
            $items = $keep
        }
        Write-Host ''
    }
    if ($items.Count -eq 0) {
        Write-Host '가져올 번역이 없습니다.' -ForegroundColor Yellow
        return
    }

    # 직접 만든 번역 모드: 원래 있던 파일의 내용이 사라질 때만 묻기
    if ($IsCustom) {
        if ($condOn -and @($items | Where-Object { $_.Ov -ne $null -and $_.Ov.Kind -eq 'P' }).Count -gt 0) {
            if (-not (Confirm-CondScriptReplace $supp)) { $condOn = $false }
        }
        $mi0 = Get-ModInfos $modsDir
        $paths = @{}
        foreach ($it in $items) {
            if ($condOn -and $it.Ov -ne $null -and $it.Ov.Kind -eq 'P') { continue }
            $ver = $null; if ($mi0.Infos.ContainsKey($it.Mod)) { $ver = $mi0.Infos[$it.Mod].Version }
            $paths[(Get-SuppCfgPath $koDir $it.Mod $ver)] = $it.Mod
        }
        if (-not (Confirm-CustomCfgRewrite $paths '가져올')) { Write-Host '가져오기를 취소했습니다. 아무것도 바뀌지 않았습니다.'; return }
    }

    Backup-Supp $supp
    if (-not (Test-Path -LiteralPath $koDir)) { New-Item -ItemType Directory -Path $koDir -Force | Out-Null }
    $mi = Get-ModInfos $modsDir
    $condMods = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $condHave = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($c in (Read-Cond $supp 'ko')) { [void]$condMods.Add($c.Mod); [void]$condHave.Add($c.Mod + $US + $c.FullKey) }

    $byMod = [ordered]@{}
    foreach ($it in $items) {
        if (-not $byMod.Contains($it.Mod)) { $byMod[$it.Mod] = New-Object System.Collections.Generic.List[object] }
        $byMod[$it.Mod].Add($it)
    }
    $added = 0; $skipExist = 0
    $changes = @{}
    $condMerges = @{}
    $warnList = New-Object System.Collections.Generic.List[string]
    foreach ($t in $byMod.Keys) {
        $normal = New-Object System.Collections.Generic.List[object]
        $cond = New-Object System.Collections.Generic.List[object]
        foreach ($it in $byMod[$t]) {
            if ($condOn -and $it.Ov -ne $null -and $it.Ov.Kind -eq 'P') {
                if ($condHave.Contains($t + $US + $it.E.FullKey)) { $skipExist++; continue }
                $cond.Add([pscustomobject]@{ Section = $it.E.Section; Key = $it.E.Key; FullKey = $it.E.FullKey; Value = $it.E.Value; En = $it.En })
                continue
            }
            if ($it.Ov -ne $null) { $warnList.Add("    ${t}: $($it.E.FullKey) ($($it.Ov.From)의 문구)") }
            $normal.Add($it.E)
        }
        $wasNew = ((Find-SuppCfg $koDir $t) -eq $null) -and -not $condMods.Contains($t)
        $na = 0; $nc = 0; $n = 0
        if ($normal.Count -gt 0) {
            $ver = $null
            if ($mi.Infos.ContainsKey($t)) { $ver = $mi.Infos[$t].Version }
            $res = Update-SuppFile (Get-SuppCfgPath $koDir $t $ver) $t $normal $true
            $n = $res.Applied; $na = $res.Added; $nc = $res.Changed
            $skipExist += $normal.Count - $res.Applied
        }
        if ($cond.Count -gt 0) { $condMerges[$t] = $cond; $n += $cond.Count }
        $changes[$t] = [pscustomobject]@{ Added = $na; Changed = $nc; New = $wasNew }
        $added += $n
        $msg = "  {0} : {1}개 가져옴" -f $t, $n
        if ($cond.Count -gt 0) { $msg += " (조건부 $($cond.Count)개)" }
        Write-Host $msg
    }
    if ($condOn -and $condMerges.Count -gt 0) {
        $cr = Update-Cond $supp $koDir $condMerges
        foreach ($m in $cr.Keys) {
            $changes[$m].Added += $cr[$m].Added
            $changes[$m].Changed += $cr[$m].Changed
        }
    }
    if ($warnList.Count -gt 0) {
        Write-Host ''
        if ($condOn) { Write-Host "[주의] 아래 $($warnList.Count)개는 다른 출처의 엔진·스크립트 문구를 바꾸는 키라서, 해당 모드가 없어도 항상 적용됩니다." -ForegroundColor Yellow }
        else { Write-Host "[주의] 아래 $($warnList.Count)개는 다른 출처의 문구를 바꾸는 키입니다. 조건부 번역 설정이 꺼져 있어서 해당 모드가 없어도 항상 적용됩니다." -ForegroundColor Yellow }
        foreach ($w in $warnList) { Write-Host $w -ForegroundColor Yellow }
    }

    # 원본 번역 모드의 의존성 이어받기 (보충 모드가 같은 순서로 로드되도록)
    $extra = New-Object System.Collections.Generic.List[string]
    foreach ($d in @($src.Info.dependencies)) {
        if ($d -eq $null) { continue }
        $dn = Get-DepName ([string]$d)
        if ($dn -ne $null -and $dn -ine 'base' -and $dn -ine $srcName -and $dn -ine $SuppName) { $extra.Add($dn) }
    }
    Update-SuppInfo $supp $koDir $extra
    if (Test-TargetOpt '체인지로그') { Update-Changelog $supp $koDir $changes $modsDir $false }
    if (-not $IsCustom) { Write-ModList $supp $koDir $modsDir }

    Write-Host ''
    Write-Host "완료: ${added}개 가져옴" -ForegroundColor Green
    if ($skipExist -gt 0) { Write-Host "  번역 모드에 이미 있어서 건너뜀: ${skipExist}개" }
    if ($same -gt 0) { Write-Host "  같은 번역이 이미 있어서 뺌: ${same}개" }
    if ($diffSkipped -gt 0) { Write-Host "  다른 번역이 이미 있어서 뺌: ${diffSkipped}개 (비교 목록 참고)" }
    if ($unknown -gt 0) { Write-Host "  파일 이름으로 모드를 알 수 없어 일반 번역으로 넣은 줄: ${unknown}개" }
    Write-Host "작업 중인 모드: $supp"
    $script:Merged = $true
    Write-Host "가져온 번역 모드($srcName)는 그대로 남아 있습니다. 더 쓰지 않는다면 mods 폴더에서 지운 뒤 1(추출)을 실행하세요."
}

function Invoke-Merge([string]$inDir) {
    $metaPath = Join-Path $inDir '.병합정보.txt'
    if (-not (Test-Path -LiteralPath $metaPath)) {
        throw "병합 정보 파일이 없습니다: $metaPath`n먼저 1(추출)을 실행하세요."
    }
    Write-Host "번역 폴더: $inDir"

    # 추출 당시 정보 읽기
    $modsDir = $null
    $transOnly = New-Object System.Collections.Generic.List[string]
    $fileMap = New-Object System.Collections.Generic.List[object]
    $meta = @{}
    $isCsv = $false
    $filledKeys = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)   # 사전으로 미리 채운 줄
    $ovl = @{}   # "모드␟키" -> P(조건부) / W(주의)
    $rLines = New-Object System.Collections.Generic.List[object]   # 조건부로 옮길 기존 번역
    $dLines = New-Object System.Collections.Generic.List[object]   # 다른 번역 모드와 겹치는 번역
    foreach ($line in [IO.File]::ReadAllLines($metaPath, [Text.Encoding]::UTF8)) {
        if ($line.Length -lt 2) { continue }
        $p = $line.Split([char[]]@($US), 5)
        if ($p[0] -ceq 'M' -and $p.Count -ge 2) { $modsDir = $p[1] }
        elseif ($p[0] -ceq 'T' -and $p.Count -ge 2) { $transOnly.Add($p[1]) }
        elseif ($p[0] -ceq 'F' -and $p.Count -ge 3) { $fileMap.Add([pscustomobject]@{ File = $p[1]; Mod = $p[2] }) }
        elseif ($p[0] -ceq 'O' -and $p.Count -ge 2 -and $p[1] -eq 'csv') { $isCsv = $true }
        elseif ($p[0] -ceq 'S' -and $p.Count -ge 3) { [void]$filledKeys.Add($p[1] + $US + $p[2]) }
        elseif ($p[0] -ceq 'D' -and $p.Count -ge 5) {
            $dq = $p[4].Split([char[]]@($US), 5)
            $dLines.Add([pscustomobject]@{ Supp = $p[1]; Mod = $p[2]; FullKey = $p[3]; Same = ($dq[0] -eq '1'); Mine = $(if ($dq.Count -ge 3) { $dq[1] } else { $null }); Other = $(if ($dq.Count -ge 3) { $dq[2] } else { $null }); Src = $(if ($dq.Count -ge 4 -and $dq[3]) { $dq[3] } else { '다른 번역 모드' }); En = $(if ($dq.Count -ge 5) { $dq[4] } else { '' }) })
        }
        elseif ($p[0] -ceq 'W' -and $p.Count -ge 3) { $script:OthVer[$p[1]] = $p[2] }
        elseif ($p[0] -ceq 'R' -and $p.Count -ge 5) { $rLines.Add([pscustomobject]@{ Supp = $p[1]; Mod = $p[2]; FullKey = $p[3]; En = $p[4] }) }
        elseif ($p[0] -ceq 'X' -and $p.Count -ge 4) { $ovl[$p[1] + $US + $p[2]] = [pscustomobject]@{ Kind = $p[3]; From = $(if ($p.Count -ge 5) { $p[4] } else { '' }) } }
        elseif ($p[0] -ceq 'K' -and $p.Count -ge 5) {
            if (-not $meta.ContainsKey($p[1])) { $meta[$p[1]] = New-Object 'System.Collections.Generic.Dictionary[string,object]' }
            $meta[$p[1]][$p[3]] = [pscustomobject]@{ Kind = $p[2]; En = $p[4] }
        }
    }
    if (-not $modsDir -or -not (Test-Path -LiteralPath $modsDir)) { throw "mods 폴더를 찾을 수 없습니다: $modsDir" }

    # 번역된 줄 모으기
    $mergesByMod = [ordered]@{}
    $cntMerge = 0; $cntSame = 0; $cntUnknown = 0; $cntFilled = 0; $skippedEnc = 0
    # 번역 항목: 모드별 파일(cfg 또는 csv)에서 읽음
    $sources = New-Object System.Collections.Generic.List[object]
    if ($isCsv) { Write-Host '추출 형식: csv' }
    foreach ($fm in $fileMap) {
        $path = Join-Path $inDir $fm.File
        if (-not (Test-Path -LiteralPath $path)) { continue }
        if ($isCsv -or $fm.File -like '*.csv') { $entries = Read-CsvTranslations $path }
        else {
            if (-not (Test-Utf8 $path)) {
                Write-Host "  [건너뜀] $($fm.File) : UTF-8 파일이 아닙니다. 메모장에서 열어 인코딩을 UTF-8로 골라 다시 저장한 뒤 병합하세요." -ForegroundColor Yellow
                $skippedEnc++
                continue
            }
            $entries = Parse-Cfg (Read-TextUtf8 $path)
        }
        $sources.Add([pscustomobject]@{ Mod = $fm.Mod; Entries = $entries })
    }
    foreach ($fm in $sources) {
        $mk = $null
        if ($meta.ContainsKey($fm.Mod)) { $mk = $meta[$fm.Mod] }
        $picked = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        foreach ($e in $fm.Entries) {
            if ($mk -eq $null -or -not $mk.ContainsKey($e.FullKey)) { $cntUnknown++; continue }
            $info = $mk[$e.FullKey]
            if ($e.Value.Trim().Length -eq 0 -or $e.Value -ceq $info.En) { $cntSame++; continue }
            $e | Add-Member -NotePropertyName En -NotePropertyValue $info.En
            $picked[$e.FullKey] = $e
            if ($filledKeys.Contains($fm.Mod + $US + $e.FullKey)) { $cntFilled++ }
        }
        if ($picked.Count -gt 0) {
            $list = New-Object System.Collections.Generic.List[object]
            foreach ($v in $picked.Values) { $list.Add($v) }
            $mergesByMod[$fm.Mod] = $list
            $cntMerge += $list.Count
        }
    }

    # 기호 검사: 번역에서 기호가 빠지거나 늘어난 줄
    $bad = New-Object System.Collections.Generic.List[object]
    foreach ($mod in $mergesByMod.Keys) {
        foreach ($e in $mergesByMod[$mod]) {
            $diff = Compare-Tokens $e.En $e.Value
            if ($diff -ne $null) { $bad.Add([pscustomobject]@{ Mod = $mod; E = $e; Diff = $diff }) }
        }
    }
    if ($bad.Count -gt 0) {
        Write-Host ''
        Write-Host "[기호 확인] 아래 $($bad.Count)줄은 원문과 기호(__1__, [item=...], \n 등)가 다릅니다." -ForegroundColor Yellow
        $shown = 0
        foreach ($b in $bad) {
            if ($shown -ge 30) { Write-Host "  ... 외 $($bad.Count - 30)줄"; break }
            $ms = '(없음)'; if ($b.Diff.Missing.Count -gt 0) { $ms = $b.Diff.Missing -join ' ' }
            $as = '(없음)'; if ($b.Diff.Added.Count -gt 0) { $as = $b.Diff.Added -join ' ' }
            Write-Host "  $($b.Mod)  $($b.E.FullKey)"
            Write-Host "     빠짐: $ms     추가됨: $as" -ForegroundColor DarkGray
            $shown++
        }
        Write-Host ''
        Write-Opt '  1  그래도 병합'
        Write-Opt '  2  이 줄들은 빼고 병합'
        Write-Opt '  3  병합 취소'
        $c = ([string](Read-Wait '번호를 고르세요 (Enter: 2)')).Trim()
        if ($c -eq '3') { Write-Host '병합을 취소했습니다. 아무것도 바뀌지 않았습니다.'; return }
        if ($c -ne '1') {
            foreach ($b in $bad) {
                [void]$mergesByMod[$b.Mod].Remove($b.E)
                $cntMerge--
                if ($filledKeys.Contains($b.Mod + $US + $b.E.FullKey)) { $cntFilled-- }
            }
            foreach ($mod in @($mergesByMod.Keys)) { if ($mergesByMod[$mod].Count -eq 0) { $mergesByMod.Remove($mod) } }
            Write-Host "기호가 다른 $($bad.Count)줄을 빼고 병합합니다."
        }
    }

    # 조건부로 옮길 기존 번역: 지금 작업 대상의 일반 번역 파일에 아직 남아 있는 것만
    Set-TargetMod $modsDir
    $supp = Join-Path (Get-WorkDir) $SuppName
    $koDir = Join-Path $supp 'locale\ko'
    $tset = Load-Settings
    $condOn = Test-TargetOpt '조건부' $tset
    $dupOn = Test-TargetOpt '겹침' $tset
    $reMoves = @{}
    $reCount = 0
    if ($condOn -and $rLines.Count -gt 0 -and (Test-Path -LiteralPath $koDir)) {
        $haveCond = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($c in (Read-Cond $supp 'ko')) { [void]$haveCond.Add($c.Mod + $US + $c.FullKey) }
        $fileVals = @{}
        foreach ($r in $rLines) {
            if ($r.Supp -ne $SuppName -or $haveCond.Contains($r.Mod + $US + $r.FullKey)) { continue }
            if (-not $fileVals.ContainsKey($r.Mod)) {
                $vals = @{}
                $nf = Find-SuppCfg $koDir $r.Mod
                if ($nf) { foreach ($e in (Parse-Cfg (Read-TextUtf8 $nf))) { $vals[$e.FullKey] = $e } }
                $fileVals[$r.Mod] = $vals
            }
            if (-not $fileVals[$r.Mod].ContainsKey($r.FullKey)) { continue }
            # 이번에 같은 키를 새로 병합하면 그쪽을 따름
            if ($mergesByMod.Contains($r.Mod) -and @($mergesByMod[$r.Mod] | Where-Object { $_.FullKey -eq $r.FullKey }).Count -gt 0) { continue }
            $e = $fileVals[$r.Mod][$r.FullKey]
            if (-not $reMoves.ContainsKey($r.Mod)) { $reMoves[$r.Mod] = New-Object System.Collections.Generic.List[object] }
            $reMoves[$r.Mod].Add([pscustomobject]@{ Section = $e.Section; Key = $e.Key; FullKey = $e.FullKey; Value = $e.Value; En = $r.En })
            $reCount++
        }
    }

    # 다른 번역 모드와 겹치는 번역: 지금도 남아 있고 이번에 새로 병합하지 않는 것만
    $dupRemove = @{}
    $dupCount = 0; $dupDiff = @{}
    if ($dupOn -and $dLines.Count -gt 0 -and (Test-Path -LiteralPath $koDir)) {
        $live = New-Object System.Collections.Generic.List[object]
        $dVals = @{}
        foreach ($d in $dLines) {
            if ($d.Supp -ne $SuppName) { continue }
            if (-not $dVals.ContainsKey($d.Mod)) {
                $h = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                $nf = Find-SuppCfg $koDir $d.Mod
                if ($nf) { foreach ($e in (Parse-Cfg (Read-TextUtf8 $nf))) { [void]$h.Add($e.FullKey) } }
                $dVals[$d.Mod] = $h
            }
            if (-not $dVals[$d.Mod].Contains($d.FullKey)) { continue }
            if ($mergesByMod.Contains($d.Mod) -and @($mergesByMod[$d.Mod] | Where-Object { $_.FullKey -eq $d.FullKey }).Count -gt 0) { continue }
            $live.Add($d)
        }
        # 확인한 키(기록과 내 번역·다른 번역이 같은 것)만 남아 있으면 묻지 않음
        $liveNew = 0; $askAll = $false; $dupLater = $false
        if ($live.Count -gt 0) {
            $dupLogM = Join-Path $ToolDir '.데이터\겹치는 번역 기록.txt'
            $seenM = New-Object 'System.Collections.Generic.Dictionary[string,string]'
            if (Test-Path -LiteralPath $dupLogM) {
                foreach ($line in [IO.File]::ReadAllLines($dupLogM, [Text.Encoding]::UTF8)) {
                    $lp = $line.Split([char[]]@($US), 4)
                    if ($lp.Count -ge 4) { $seenM[$lp[0] + $US + $lp[1] + $US + $lp[2]] = $lp[3] }
                }
            }
            foreach ($d in $live) {
                $sk = $d.Supp + $US + $d.Mod + $US + $d.FullKey
                if ($d.Mine -eq $null -or -not $seenM.ContainsKey($sk) -or $seenM[$sk] -cne ($d.Mine + $US + $d.Other)) { $liveNew++ }
            }
            # 병합할 번역이 없으면(겹치는 번역을 정리하려고 고른 것) 확인한 키만 있어도 물음
            $askAll = ($liveNew -eq 0 -and $cntMerge -eq 0 -and $reCount -eq 0)
            if ($liveNew -eq 0 -and -not $askAll) {
                $ns0 = @($live | Where-Object { $_.Same }).Count
                Write-Host ''
                Write-DupCount 0 " (전체: 같음 ${ns0}개 / 다름 $($live.Count - $ns0)개, 모두 확인한 키라서 묻지 않습니다)"
            }
        }
        if ($live.Count -gt 0 -and ($liveNew -gt 0 -or $askAll)) {
            $ns = @($live | Where-Object { $_.Same }).Count; $nd = $live.Count - $ns
            # 겹치는 번역 확인.txt에서 지운 키: 파일에 나와야 할 키(번역이 다른 키) 중 지금 파일에 키 줄이 없는 것
            $gone = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            $keptPath = Join-Path $inDir '겹치는 번역 확인.txt'
            $hasFile = Test-Path -LiteralPath $keptPath
            if ($hasFile) {
                $inFile = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                $km = $null
                $keptLines = [IO.File]::ReadAllLines($keptPath, [Text.Encoding]::UTF8)
                # 1.4 모양(▶ 키 줄)인지, 예전 모양인지
                $newFmt = $false
                foreach ($kl in $keptLines) { if ($kl.StartsWith('▶') -or $kl.StartsWith('── ')) { $newFmt = $true; break } }
                foreach ($kl in $keptLines) {
                    if ($newFmt) {
                        # 모드 줄을 실수로 지워도 키가 지워지지 않게, 키 이름만으로 확인
                        $mk = [regex]::Match($kl, '^▶\s*(\S+)')
                        if ($mk.Success) { [void]$inFile.Add($mk.Groups[1].Value) }
                        continue
                    }
                    if ($kl.StartsWith('[')) { $km = 'sec'; continue }
                    $mm = [regex]::Match($kl, '^  (\S.*?): 같음 \d+개 / 다름 \d+개')
                    if ($mm.Success) { $km = $mm.Groups[1].Value; continue }
                    $mk = [regex]::Match($kl, '^\s+(?:-\s+)?([^\s(]+)(?:\s*$|\s+\()')
                    if ($mk.Success -and $km -ne $null) { [void]$inFile.Add($mk.Groups[1].Value) }
                }
                foreach ($d in $live) {
                    if ($d.Same) { continue }
                    if (-not $inFile.Contains($d.FullKey)) { [void]$gone.Add($d.Mod + $US + $d.FullKey) }
                }
            }
            $nk = $gone.Count
            Write-Host ''
            if ($askAll) { Write-DupCount 0 " (전체: 같음 ${ns}개 / 다름 ${nd}개, 모두 확인한 키)" }
            else { Write-DupCount $liveNew " (전체: 같음 ${ns}개 / 다름 ${nd}개, 겹치는 번역 확인.txt 참고)" }
            if ($IsCustom) { Write-Host '  게임에는 나중에 불러오는 모드의 번역이 보입니다.' }
            else { Write-Host "  ${SuppTitle}이(가) 나중에 적용되어 지금은 ${TargetLabel}의 번역이 보입니다." }
            Write-Opt '  1  나중에 (지금은 정리하지 않음, 다음 추출과 병합 때 다시 알림)'
            Write-Opt '  2  내 번역 그대로 쓰기 (확인한 키로 넘김)'
            Write-Opt '  3  같은 것만 지움 (게임에 보이는 번역은 그대로)'
            Write-Opt '  4  모두 다른 번역 쓰기 (내 번역에서 지움, 게임에 다른 번역이 보임)'
            Write-Opt "  5  파일에서 지운 키만 다른 번역 쓰기, 나머지는 내 번역 (겹치는 번역 확인.txt에서 지운 키 ${nk}개)"
            $dc = ''
            while ($true) {
                $c5 = ([string](Read-Wait '번호를 고르세요 (Enter: 1)')).Trim()
                if ($c5 -eq '' -or $c5 -eq '1') { $dc = ''; break }
                if ($c5 -eq '2') { $dc = '1'; break }
                if ($c5 -eq '3') { $dc = '2'; break }
                if ($c5 -eq '4') { $dc = '3'; break }
                if ($c5 -eq '5' -and $nk -gt 0) { $dc = '4'; break }
                if ($c5 -eq '5') {
                    if (-not $hasFile) { Write-Host '  겹치는 번역 확인.txt가 없습니다. 다시 추출하면 만들어집니다.' -ForegroundColor Yellow }
                    else { Write-Host '  파일에서 지운 키가 없습니다. 다른 번역으로 바꿀 키 줄을 지우고 저장한 뒤 다시 고르세요.' -ForegroundColor Yellow }
                    continue
                }
                Write-Host '  목록에 있는 번호를 고르세요.' -ForegroundColor Yellow
            }
            if ($dc -eq '') { $dupLater = $true; Write-Host '  겹치는 번역은 나중에 정리합니다.' }
            if ($dc -eq '2' -or $dc -eq '3' -or $dc -eq '4') {
                foreach ($d in $live) {
                    if ($dc -eq '2' -and -not $d.Same) { continue }
                    if ($dc -eq '4' -and ($d.Same -or -not $gone.Contains($d.Mod + $US + $d.FullKey))) { continue }
                    if (-not $dupRemove.ContainsKey($d.Mod)) { $dupRemove[$d.Mod] = New-Object System.Collections.Generic.List[string] }
                    $dupRemove[$d.Mod].Add($d.FullKey)
                    $dupCount++
                    if (-not $d.Same) { if ($dupDiff.ContainsKey($d.Mod)) { $dupDiff[$d.Mod]++ } else { $dupDiff[$d.Mod] = 1 } }
                }
            }
        }
    }

    # 겹치는 번역 질문에 답했으면(또는 확인할 것이 없으면) 이번 추출의 겹치는 키를 "확인한 키"로 기록 (나중에를 고르면 기록하지 않음)
    if ($dupOn -and $dLines.Count -gt 0 -and -not $dupLater) {
        try {
            $dupLog = Join-Path $ToolDir '.데이터\겹치는 번역 기록.txt'
            $seenD = New-Object 'System.Collections.Generic.Dictionary[string,string]'
            if (Test-Path -LiteralPath $dupLog) {
                foreach ($line in [IO.File]::ReadAllLines($dupLog, [Text.Encoding]::UTF8)) {
                    $lp = $line.Split([char[]]@($US), 4)
                    if ($lp.Count -ge 4) { $seenD[$lp[0] + $US + $lp[1] + $US + $lp[2]] = $lp[3] }
                }
            }
            foreach ($d in $dLines) {
                if ($d.Supp -ne $SuppName -or $d.Mine -eq $null) { continue }
                $seenD[$d.Supp + $US + $d.Mod + $US + $d.FullKey] = $d.Mine + $US + $d.Other
            }
            $lg = New-Object System.Text.StringBuilder
            foreach ($kv in $seenD.GetEnumerator()) { [void]$lg.Append($kv.Key).Append($US).Append($kv.Value).Append("`r`n") }
            $ldir = Split-Path -Parent $dupLog
            if (-not (Test-Path -LiteralPath $ldir)) { New-Item -ItemType Directory -Path $ldir -Force | Out-Null }
            Write-TextUtf8 $dupLog $lg.ToString()
        } catch { Write-Host "  [경고] 겹치는 번역 기록을 저장하지 못했습니다: $($_.Exception.Message)" -ForegroundColor Yellow }
        # 겹치는 번역 확인.txt와 요약.txt를 새 기록에 맞게 다시 씀 (지운 키는 빼고, 나머지는 모두 확인한 키)
        try {
            $left = New-Object System.Collections.Generic.List[object]
            foreach ($d in $dLines) {
                if ($d.Supp -ne $SuppName -or $d.Mine -eq $null) { continue }
                if ($dupRemove.ContainsKey($d.Mod) -and $dupRemove[$d.Mod].Contains($d.FullKey)) { continue }
                $left.Add([pscustomobject]@{ Mod = $d.Mod; FullKey = $d.FullKey; Mine = $d.Mine; Other = $d.Other; Src = $d.Src; Same = $d.Same; IsNew = $false; En = $d.En })
            }
            $part = Write-DupReport $left $inDir
            $sumPath = Join-Path $inDir '요약.txt'
            if (Test-Path -LiteralPath $sumPath) {
                $st = Read-TextUtf8 $sumPath
                $rx = [regex]'(?s)\r\n\[다른 번역 모드와 겹치는 번역\] .*?(?=\r\n\[|\z)'
                if ($rx.IsMatch($st)) { Write-TextUtf8 $sumPath $rx.Replace($st, $part.Replace('$', '$$'), 1) }
            }
        } catch { Write-Host "  [경고] 겹치는 번역 확인.txt를 다시 쓰지 못했습니다: $($_.Exception.Message)" -ForegroundColor Yellow }
    }

    if ($cntMerge -eq 0 -and $reCount -eq 0 -and $dupCount -eq 0) {
        Write-Host ''
        Write-Host "병합할 번역이 없습니다. (비어 있거나 영어 그대로인 줄 ${cntSame}개)" -ForegroundColor Yellow
        return
    }

    $script:LastModsDir = $modsDir
    if ($IsPersonal -or $IsCustom) { Write-Host "작업 대상에 병합합니다: $SuppTitle" }

    # 직접 만든 번역 모드: 원래 있던 파일의 내용이 사라질 때만 묻기
    if ($IsCustom) {
        $mi0 = Get-ModInfos $modsDir
        if ($condOn) {
            $needCond = ($reMoves.Count -gt 0) -or (Test-Path -LiteralPath (Join-Path $koDir '_conditional.cfg'))
            if (-not $needCond) {
                foreach ($mod in $mergesByMod.Keys) { foreach ($e in $mergesByMod[$mod]) { $ok = $mod + $US + $e.FullKey; if ($ovl.ContainsKey($ok) -and $ovl[$ok].Kind -eq 'P') { $needCond = $true } } }
            }
            if ($needCond -and -not (Confirm-CondScriptReplace $supp)) { $condOn = $false; $reMoves = @{} }
        }
        $paths = @{}
        foreach ($mod in $mergesByMod.Keys) {
            $hasNormal = $false
            foreach ($e in $mergesByMod[$mod]) { $ok = $mod + $US + $e.FullKey; if (-not ($condOn -and $ovl.ContainsKey($ok) -and $ovl[$ok].Kind -eq 'P')) { $hasNormal = $true } }
            if (-not $hasNormal) { continue }
            $ver = $null; if ($mi0.Infos.ContainsKey($mod)) { $ver = $mi0.Infos[$mod].Version }
            $paths[(Get-SuppCfgPath $koDir $mod $ver)] = $mod
        }
        if (-not (Confirm-CustomCfgRewrite $paths '병합')) { Write-Host '병합을 취소했습니다. 아무것도 바뀌지 않았습니다.'; return }
    }

    Backup-Supp $supp
    if (-not (Test-Path -LiteralPath $koDir)) { New-Item -ItemType Directory -Path $koDir -Force | Out-Null }
    $mi = Get-ModInfos $modsDir
    $condMods = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($c in (Read-Cond $supp 'ko')) { [void]$condMods.Add($c.Mod) }

    # 병합: 다른 출처의 개체 문구를 바꾸는 키는 조건부 번역으로, 나머지는 일반 번역으로
    $changes = @{}
    $condMerges = @{}
    $warnList = New-Object System.Collections.Generic.List[string]
    foreach ($mod in $mergesByMod.Keys) {
        $normal = New-Object System.Collections.Generic.List[object]
        $cond = New-Object System.Collections.Generic.List[object]
        foreach ($e in $mergesByMod[$mod]) {
            $ok = $mod + $US + $e.FullKey
            if ($condOn -and $ovl.ContainsKey($ok) -and $ovl[$ok].Kind -eq 'P') { $cond.Add($e); continue }
            if ($ovl.ContainsKey($ok)) { $warnList.Add("    ${mod}: $($e.FullKey) ($($ovl[$ok].From)의 문구)") }
            $normal.Add($e)
        }
        $na = 0; $nc = 0
        $wasNew = ((Find-SuppCfg $koDir $mod) -eq $null) -and -not $condMods.Contains($mod)
        if ($normal.Count -gt 0) {
            $ver = $null
            if ($mi.Infos.ContainsKey($mod)) { $ver = $mi.Infos[$mod].Version }
            $r = Update-SuppFile (Get-SuppCfgPath $koDir $mod $ver) $mod $normal $false
            $na += $r.Added; $nc += $r.Changed
        }
        if ($cond.Count -gt 0) { $condMerges[$mod] = $cond }
        $changes[$mod] = [pscustomobject]@{ Added = $na; Changed = $nc; New = $wasNew }
        $msg = "  {0} : {1}개 병합" -f $mod, $mergesByMod[$mod].Count
        if ($cond.Count -gt 0) { $msg += " (조건부 $($cond.Count)개)" }
        Write-Host $msg
    }
    # 기존 번역을 조건부로 옮기기 (체인지로그에는 수정으로)
    foreach ($m in $reMoves.Keys) {
        if (-not $condMerges.ContainsKey($m)) { $condMerges[$m] = New-Object System.Collections.Generic.List[object] }
        foreach ($x in $reMoves[$m]) { $condMerges[$m].Add($x) }
        if (-not $changes.ContainsKey($m)) { $changes[$m] = [pscustomobject]@{ Added = 0; Changed = 0; New = $false } }
        $changes[$m].Changed += $reMoves[$m].Count
        Write-Host ("  {0} : 기존 번역 {1}개를 조건부로 옮김" -f $m, $reMoves[$m].Count)
    }
    if ($condOn -and ($condMerges.Count -gt 0 -or (Test-Path -LiteralPath (Join-Path $koDir '_conditional.cfg')))) {
        $cr = Update-Cond $supp $koDir $condMerges
        foreach ($m in $cr.Keys) {
            $changes[$m].Added += $cr[$m].Added
            $changes[$m].Changed += $cr[$m].Changed
        }
    }
    # 겹치는 번역 지우기 (다른 번역이 보이게 되는 것만 체인지로그에 removed로)
    $goneMods = New-Object System.Collections.Generic.List[string]   # 번역이 모두 없어진 모드 (info.json 의존성에서 뺌)
    foreach ($m in $dupRemove.Keys) {
        $nf = Find-SuppCfg $koDir $m
        if (-not $nf) { continue }
        Remove-SuppKeys $nf $dupRemove[$m]
        if (-not (Find-SuppCfg $koDir $m)) { $goneMods.Add($m) }
        if ($dupDiff.ContainsKey($m)) {
            if (-not $changes.ContainsKey($m)) { $changes[$m] = [pscustomobject]@{ Added = 0; Changed = 0; New = $false } }
            if ($changes[$m].PSObject.Properties['Removed'] -eq $null) { $changes[$m] | Add-Member -NotePropertyName Removed -NotePropertyValue 0 }
            $changes[$m].Removed += $dupDiff[$m]
        }
        Write-Host ("  {0} : 겹치는 번역 {1}개 정리" -f $m, $dupRemove[$m].Count)
    }
    if ($warnList.Count -gt 0) {
        Write-Host ''
        if ($condOn) { Write-Host "[주의] 아래 $($warnList.Count)개는 다른 출처의 엔진·스크립트 문구를 바꾸는 키라서, 해당 모드가 없어도 항상 적용됩니다." -ForegroundColor Yellow }
        else { Write-Host "[주의] 아래 $($warnList.Count)개는 다른 출처의 문구를 바꾸는 키입니다. 조건부 번역 설정이 꺼져 있어서 해당 모드가 없어도 항상 적용됩니다." -ForegroundColor Yellow }
        foreach ($w in $warnList) { Write-Host $w -ForegroundColor Yellow }
        Write-Host ''
    }

    Update-SuppInfo $supp $koDir $transOnly $goneMods
    if (Test-TargetOpt '체인지로그') { Update-Changelog $supp $koDir $changes $modsDir $false }
    if (-not $IsCustom) { Write-ModList $supp $koDir $modsDir }

    # 원문 스냅샷 갱신 (번역한 시점의 영어 원문으로 기록)
    $snapPath = Join-Path $ToolDir '.데이터\원문스냅샷.txt'
    $snap = Load-Snapshot $snapPath
    $koSnapPath = Join-Path $ToolDir '.데이터\번역스냅샷.txt'
    $koSnap = Load-Snapshot $koSnapPath
    foreach ($mod in $mergesByMod.Keys) {
        if (-not $snap.ContainsKey($mod)) { $snap[$mod] = New-Object 'System.Collections.Generic.Dictionary[string,string]' }
        if (-not $koSnap.ContainsKey($mod)) { $koSnap[$mod] = New-Object 'System.Collections.Generic.Dictionary[string,string]' }
        foreach ($e in $mergesByMod[$mod]) { $snap[$mod][$e.FullKey] = $e.En; $koSnap[$mod][$e.FullKey] = $e.Value }
    }
    Save-Snapshot $snapPath $snap
    Save-Snapshot $koSnapPath $koSnap

    Write-Host ''
    Write-Host "완료: ${cntMerge}개 병합 / 영어 그대로라 건너뜀 ${cntSame}개" -ForegroundColor Green
    if ($reCount -gt 0) { Write-Host "  기존 번역 ${reCount}개를 조건부 번역으로 옮겼습니다." }
    if ($dupCount -gt 0) { Write-Host "  다른 번역 모드와 겹치는 번역 ${dupCount}개를 정리했습니다. (다른 번역이 보입니다)" }
    if ($cntFilled -gt 0) { Write-Host "  (사전 번역으로 미리 채운 줄 ${cntFilled}개 포함)" }
    if ($cntUnknown -gt 0) { Write-Host "추출 목록에 없는 키 ${cntUnknown}개는 건너뛰었습니다." }
    Write-Host "작업 중인 모드: $supp"
    $script:Merged = $true

    # 병합을 마친 untranslated 폴더는 보관\병합한 번역 폴더로 옮김 (도구 폴더의 untranslated일 때만)
    $defIn = Join-Path $ToolDir 'untranslated'
    $resolvedIn = (Resolve-Path -LiteralPath $inDir).ProviderPath.TrimEnd('\')
    if ($skippedEnc -gt 0) {
        Write-Host ''
        Write-Host "UTF-8이 아니라서 건너뛴 파일이 ${skippedEnc}개 있어 untranslated 폴더를 그대로 둡니다." -ForegroundColor Yellow
        Write-Host '그 파일을 UTF-8로 다시 저장한 뒤 모드 번역 도우미.bat을 한 번 더 실행하세요. (이미 병합한 줄은 다시 병합해도 괜찮습니다)'
    } elseif ((Test-Path -LiteralPath $defIn) -and $resolvedIn -ieq (Resolve-Path -LiteralPath $defIn).ProviderPath.TrimEnd('\')) {
        try {
            $doneRoot = Join-Path $ToolDir '보관\병합한 번역'
            if (-not (Test-Path -LiteralPath $doneRoot)) { New-Item -ItemType Directory -Path $doneRoot -Force | Out-Null }
            $doneDir = Join-Path $doneRoot ('untranslated_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
            Move-Item -LiteralPath $inDir -Destination $doneDir
            Write-Host "병합한 번역 폴더를 옮겼습니다: $doneDir"
            Prune-Archive $doneRoot '병합보관'
            Write-Host '새로 번역할 키가 필요하면 1(추출)을 다시 실행하세요.'
        } catch {
            Write-Host "  [경고] untranslated 폴더를 옮기지 못했습니다 (파일이 열려 있을 수 있음): $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
}

# 버전 올리기: 바꿨으면 $true
function Invoke-Version {
    $supp = Join-Path (Get-WorkDir) $SuppName
    $infoPath = Join-Path $supp 'info.json'
    if (-not (Test-Path -LiteralPath $infoPath)) { throw "작업 중인 모드의 info.json이 없습니다: $infoPath`n먼저 번역을 병합하세요." }

    $text = [IO.File]::ReadAllText($infoPath, [Text.Encoding]::UTF8)
    $rx = [regex]'("version"\s*:\s*")([^"]*)(")'
    $m = $rx.Match($text)
    if (-not $m.Success) { throw "info.json에서 version 항목을 찾지 못했습니다." }
    $cur = $m.Groups[2].Value
    if ($cur -notmatch '^(\d+)\.(\d+)\.(\d+)$') { throw "현재 버전 형식이 올바르지 않습니다: $cur" }
    $a = [int]$Matches[1]; $b = [int]$Matches[2]; $c = [int]$Matches[3]

    Write-Host "작업 중인 모드: $supp"
    Write-Host ''
    Write-Host "현재 버전: $cur" -ForegroundColor Green
    Write-Host ''
    Write-Opt ("  1  작은 수정   {0} -> {1}.{2}.{3}" -f $cur, $a, $b, ($c + 1))
    Write-Opt ("  2  기능 추가   {0} -> {1}.{2}.0" -f $cur, $a, ($b + 1))
    Write-Opt ("  3  큰 변경     {0} -> {1}.0.0" -f $cur, ($a + 1))
    Write-Opt "  4  직접 입력"
    Write-Host ''
    $sel = (Read-Host '번호를 고르세요 (그 외: 취소)').Trim()

    $new = $null
    switch ($sel) {
        '1' { $new = "$a.$b.$($c + 1)" }
        '2' { $new = "$a.$($b + 1).0" }
        '3' { $new = "$($a + 1).0.0" }
        '4' {
            $new = (Read-Host '새 버전 (예: 1.2.0)').Trim()
            if ($new -notmatch '^\d+\.\d+\.\d+$') { throw "버전은 숫자.숫자.숫자 형식이어야 합니다: $new" }
        }
        default { Write-Host '취소했습니다.'; return $false }
    }

    $nv = $new.Split('.') | ForEach-Object { [int]$_ }
    $cmp = 0
    foreach ($i in 0, 1, 2) {
        $o = @($a, $b, $c)[$i]
        if ($nv[$i] -gt $o) { $cmp = 1; break }
        if ($nv[$i] -lt $o) { $cmp = -1; break }
    }
    if ($cmp -le 0) { throw "새 버전($new)은 현재 버전($cur)보다 높아야 합니다." }
    $new = ($nv -join '.')

    Write-Host ''
    $ok = (Read-Host "버전을 $cur -> $new (으)로 바꿀까요? (Y/N, Enter: Y)").Trim()
    if ($ok -ne '' -and $ok -notmatch '^[Yyㅛ]') { Write-Host '취소했습니다.'; return $false }

    $text = $rx.Replace($text, ('${1}' + $new + '${3}'), 1)
    [IO.File]::WriteAllText($infoPath, $text, $Utf8NoBom)

    Write-Host ''
    Write-Host "완료: 버전을 $new (으)로 바꿨습니다." -ForegroundColor Green
    Write-Host '다음 병합부터 체인지로그에 새 버전 항목이 만들어집니다.'
    return $true
}

# 모드 파일 만들기: 작업 중인 모드를 mods 폴더에 "모드이름_버전.zip"으로 만듦 (모드 포털 업로드용과 같은 형식)
function Invoke-Build {
    $supp = Join-Path (Get-WorkDir) $SuppName
    if (-not (Test-Path -LiteralPath $supp -PathType Container)) { throw "작업 중인 모드가 없습니다: $supp`n먼저 번역을 병합하세요." }
    $supp = (Resolve-Path -LiteralPath $supp).ProviderPath
    $modsDir = $script:LastModsDir
    if (-not $modsDir) { $modsDir = Find-ModsDir '' }

    $infoPath = Join-Path $supp 'info.json'
    if (-not (Test-Path -LiteralPath $infoPath)) { throw "info.json이 없습니다: $infoPath" }
    $info = $null
    try { $info = (Read-TextUtf8 $infoPath) | ConvertFrom-Json } catch { throw "info.json을 읽을 수 없습니다. 형식을 확인하세요: $($_.Exception.Message)" }
    $name = [string]$info.name; $version = [string]$info.version
    if (-not $name) { throw "info.json에 name이 없습니다." }
    if ($version -notmatch '^\d+\.\d+\.\d+$') { throw "info.json의 version이 올바르지 않습니다 (예: 1.0.0): $version" }
    if (-not $info.factorio_version) { throw "info.json에 factorio_version이 없습니다." }
    if (-not (Test-Path -LiteralPath (Join-Path $supp 'locale'))) { throw "locale 폴더가 없습니다." }
    Add-PersonalThumb $supp
    $cmpPath = Join-Path $supp $CompareFileName
    if (-not (Test-TargetOpt '비교파일' $null) -and (Test-Path -LiteralPath $cmpPath)) { Remove-Item -LiteralPath $cmpPath -Force -ErrorAction SilentlyContinue }
    $oldCmp = Join-Path $supp $OldCompareFileName
    if (Test-Path -LiteralPath $oldCmp) { Remove-Item -LiteralPath $oldCmp -Force -ErrorAction SilentlyContinue }
    Write-Host "모드 파일 만들기: $name $version"

    $warn = 0
    $cl = Join-Path $supp 'changelog.txt'
    if (-not (Test-Path -LiteralPath $cl)) {
        Write-Host '  [참고] changelog.txt가 없습니다.' -ForegroundColor DarkGray
    } else {
        if (-not [regex]::IsMatch((Read-TextUtf8 $cl), '(?m)^Version:\s*' + [regex]::Escape($version) + '\s*$')) {
            Write-Host "  [경고] changelog.txt에 $version 버전 항목이 없습니다." -ForegroundColor Yellow; $warn++
        }
        $ce = Test-Changelog $cl
        if ($ce.Count -gt 0) {
            Write-Host "  [경고] changelog.txt 형식 문제 $($ce.Count)개 (모드 파일은 만들지만, 게임에서 체인지로그를 읽지 못할 수 있습니다)" -ForegroundColor Yellow
            $shown = 0
            foreach ($x in $ce) { if ($shown -ge 10) { Write-Host "    ... 외 $($ce.Count - 10)개" -ForegroundColor Yellow; break }; Write-Host "    $x" -ForegroundColor Yellow; $shown++ }
            $warn++
        }
    }
    # 조건부 번역 스크립트를 도구에 든 최신 내용으로
    if (Test-Path -LiteralPath (Join-Path $supp 'conditional.lua')) {
        if ($IsCustom -and (Test-CondScriptForeign $supp)) { Write-Host '  [주의] data-final-fixes.lua가 도구 스크립트가 아니라서 그대로 둡니다. 조건부 번역이 적용되지 않을 수 있습니다.' -ForegroundColor Yellow }
        else { Update-CondScript $supp }
    }

    # 예전 방식(mods 폴더에 직접 둔 모드 폴더)이 남아 있으면 같은 모드가 둘이 됨
    $oldDir = Join-Path $modsDir $name
    if (Test-Path -LiteralPath $oldDir -PathType Container) {
        Write-Host "  [경고] mods 폴더에 $name 폴더가 남아 있습니다. 같은 모드가 두 개가 되니 그 폴더를 지우세요." -ForegroundColor Yellow
        Write-Host "         (작업 중인 모드로 옮기지 않았다면 먼저 옮기세요: $oldDir)" -ForegroundColor Yellow
        $warn++
    }

    $top = "${name}_$version"
    $zipPath = Join-Path $modsDir ($top + '.zip')
    $tmpPath = $zipPath + '.tmp'
    if (Test-Path -LiteralPath $tmpPath) { Remove-Item -LiteralPath $tmpPath -Force }

    # 임시 파일에 먼저 만들고 바꿔 끼움 (게임이 켜져 있어 바꿀 수 없으면 원래 파일은 그대로)
    $files = @(Get-ChildItem -LiteralPath $supp -Recurse -File | Sort-Object FullName)
    $fs = [IO.File]::Open($tmpPath, [IO.FileMode]::CreateNew)
    try {
        $za = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($f in $files) {
                $rel = $f.FullName.Substring($supp.Length).TrimStart('\', '/').Replace('\', '/')
                $entry = $za.CreateEntry("$top/$rel", [IO.Compression.CompressionLevel]::Optimal)
                $entry.LastWriteTime = $f.LastWriteTime
                $es = $entry.Open()
                try {
                    $src = [IO.File]::OpenRead($f.FullName)
                    try { $src.CopyTo($es) } finally { $src.Dispose() }
                } finally { $es.Dispose() }
            }
        } finally { $za.Dispose() }
    } finally { $fs.Dispose() }

    try {
        if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force -ErrorAction Stop }
        Move-Item -LiteralPath $tmpPath -Destination $zipPath -ErrorAction Stop
    } catch {
        Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue
        throw "모드 파일을 바꾸지 못했습니다. 팩토리오가 켜져 있다면 끈 뒤 다시 실행하세요.`n($($_.Exception.Message))"
    }

    # 같은 모드의 다른 버전 zip은 지움
    $re = '^' + [regex]::Escape($name) + '_\d+\.\d+\.\d+\.zip$'
    foreach ($z in @(Get-ChildItem -LiteralPath $modsDir -File -Filter "${name}_*.zip")) {
        if ($z.Name -ne ($top + '.zip') -and $z.Name -match $re) {
            try { Remove-Item -LiteralPath $z.FullName -Force -ErrorAction Stop; Write-Host "  예전 버전을 지웠습니다: $($z.Name)" }
            catch { Write-Host "  [경고] 예전 버전을 지우지 못했습니다: $($z.Name) (팩토리오가 켜져 있으면 끈 뒤 직접 지우세요)" -ForegroundColor Yellow; $warn++ }
        }
    }

    $size = [math]::Round((Get-Item -LiteralPath $zipPath).Length / 1KB, 1)
    Write-Host ''
    Write-Host "완료: $zipPath (파일 $($files.Count)개, ${size} KB)" -ForegroundColor Green
    if ($warn -gt 0) { Write-Host "경고 ${warn}개가 있습니다. 위 내용을 확인하세요." -ForegroundColor Yellow }
    Write-Host '이 파일을 그대로 모드 포털에 올리거나 공유할 수 있습니다.'
    Write-Host '팩토리오를 다시 시작하고, 모드 메뉴에서 이 모드가 활성화되어 있는지 확인하세요.'
    Write-Host ''
    $oa = ([string](Read-Wait '모드 파일이 있는 폴더를 파일 탐색기로 열까요? (Y/N, Enter: N)')).Trim()
    if ($oa -eq 'Y' -or $oa -eq 'y') {
        try { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"' + $zipPath + '"') }
        catch { Write-Host "  [경고] 파일 탐색기를 열지 못했습니다: $($_.Exception.Message)" -ForegroundColor Yellow }
    }
}

# 병합 또는 병합하고 모드 파일 만들기
function Invoke-MergeThenAsk([string]$Path, [bool]$IsImport) {
    $script:Merged = $false
    if ($IsImport) { Invoke-Import $Path } else { Invoke-Merge $Path }
    if (-not $script:Merged) { return }
    Write-Host ''
    $b = ([string](Read-Wait '바로 모드 파일도 만들까요? (Y/N, Enter: N)')).Trim()
    if ($b -match '^[Yyㅛ]') { Write-Host ''; Invoke-Build }
    else { Write-Host '모드 파일은 만들지 않았습니다. 게임에 반영하려면 메뉴의 3(모드 파일 만들기)을 실행하세요.' }
}

$HelperIcon = @'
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
TkSuQmCC
'@

# ===== 바로 가기 (아이콘) =====
# .bat에는 아이콘을 붙일 수 없어서, 같은 폴더에 아이콘을 붙인 바로 가기를 만들고 .bat은 숨김
# 폴더를 옮겨 바로 가기가 끊어지면 .bat을 한 번 실행하면 다시 만들어짐
function Update-Shortcut([string]$Name, [string]$IcoData) {
    try {
        $bat = $env:LOC_SCRIPT
        if (-not $bat) { return }
        $dir = Split-Path -Parent $bat
        $dd = Join-Path $dir '.데이터'
        if (-not (Test-Path -LiteralPath $dd)) { New-Item -ItemType Directory -Path $dd -Force | Out-Null }
        $ico = Join-Path $dd ($Name + '.ico')
        if (-not (Test-Path -LiteralPath $ico)) { [IO.File]::WriteAllBytes($ico, [Convert]::FromBase64String(($IcoData -replace '\s', ''))) }
        $lnk = Join-Path $dir ($Name + '.lnk')
        $sh = New-Object -ComObject WScript.Shell
        $need = $true
        if (Test-Path -LiteralPath $lnk) {
            $cur = $sh.CreateShortcut($lnk)
            if ($cur.TargetPath -ieq $bat -and $cur.IconLocation -like ($ico + '*')) { $need = $false }
        }
        if ($need) {
            $s = $sh.CreateShortcut($lnk)
            $s.TargetPath = $bat
            $s.WorkingDirectory = $dir
            $s.IconLocation = "$ico,0"
            $s.Description = $Name
            $s.Save()
            Write-Host "아이콘을 붙인 바로 가기를 만들었습니다: $Name (다음부터는 이걸 실행하세요)" -ForegroundColor DarkGray
        }
        $fi = Get-Item -LiteralPath $bat -Force
        if (-not ($fi.Attributes -band [IO.FileAttributes]::Hidden)) { $fi.Attributes = $fi.Attributes -bor [IO.FileAttributes]::Hidden }
    } catch { }
}

# ===== 걸린 시간 =====
$script:Watch = New-Object System.Diagnostics.Stopwatch
function Start-Timer { $script:Watch.Reset(); $script:Watch.Start() }
# 작업 중 질문: 대답을 기다린 시간은 빼고 셈
# 겹치는 번역 한 줄: "새로 겹치거나 바뀐 키 N개"는 N이 0이 아닐 때만 노란색
function Write-DupCount([int]$New, [string]$Tail) {
    Write-Host '다른 번역 모드와 겹치는 번역: ' -NoNewline
    if ($New -gt 0) { Write-Host "새로 겹치거나 바뀐 키 ${New}개" -ForegroundColor Yellow -NoNewline }
    else { Write-Host "새로 겹치거나 바뀐 키 0개" -NoNewline }
    Write-Host $Tail
}

# 메뉴 선택지: 번호와 이름은 색, 뒤의 설명(괄호나 세 칸 띄운 뒤)은 기본색
function Write-Opt([string]$Line) {
    if ($Line.Length -le 6) { Write-Host $Line -ForegroundColor Cyan; return }
    $i = $Line.IndexOf(' (', 5)
    $j = $Line.IndexOf('   ', 5)
    if ($j -ge 0 -and ($i -lt 0 -or $j -lt $i)) { $i = $j }
    if ($i -lt 0) { Write-Host $Line -ForegroundColor Cyan; return }
    Write-Host $Line.Substring(0, $i) -ForegroundColor Cyan -NoNewline
    Write-Host $Line.Substring($i)
}

function Read-Wait([string]$Prompt) {
    $run = $script:Watch.IsRunning
    if ($run) { $script:Watch.Stop() }
    $a = Read-Host $Prompt
    if ($run) { $script:Watch.Start() }
    return $a
}
function Show-Elapsed {
    if ($script:Watch.ElapsedTicks -eq 0) { return }
    $script:Watch.Stop()
    $t = $script:Watch.Elapsed
    if ($t.TotalSeconds -lt 60) { $txt = '{0:N1}초' -f $t.TotalSeconds }
    else { $txt = '{0}분 {1}초' -f [int][Math]::Floor($t.TotalMinutes), $t.Seconds }
    Write-Host ''
    Write-Host "걸린 시간: $txt" -ForegroundColor DarkGray
}

# 메뉴 4: 버전 · 체인지로그 관리 (하나 마치면 이 목록으로 돌아옴)
function Invoke-VersionMenu {
    while ($true) {
        $cur = '(아직 없음)'
        try {
            $ip = Join-Path (Join-Path (Get-WorkDir) $SuppName) 'info.json'
            if (Test-Path -LiteralPath $ip) { $cur = [string]((Read-TextUtf8 $ip) | ConvertFrom-Json).version }
        } catch { }
        Write-Host "버전 · 체인지로그 관리 ($TargetLabel $cur)"
        Write-Opt '  1  버전 올리기'
        Write-Opt '  2  체인지로그 항목 추가 · 지우기'
        $a = ([string](Read-Host '번호를 고르세요 (Enter: 메인 메뉴로)')).Trim()
        Write-Host ''
        if ($a -ne '1' -and $a -ne '2') { return }
        try {
            if ($a -eq '1') { [void](Invoke-Version) } else { Invoke-ChangelogEntry }
        } catch {
            Write-Host "[오류] $($_.Exception.Message)" -ForegroundColor Red
        }
        Write-Host ''
    }
}

# 메뉴 5: 작업 대상 바꾸기 (작업 중인 모드 폴더의 번역 모드 중에서)
function Invoke-ChooseTarget {
    $cands = Get-TargetCandidates
    $hasMain = Test-MainExists
    $list = New-Object System.Collections.Generic.List[object]
    if ($hasMain) { $list.Add([pscustomobject]@{ Name = $MainName; Key = 'main'; Label = '한글화 보충 (제작용)' }) }
    $pl = '개인용 번역'
    if ($hasMain) { $pl += ' (점검용)' }
    if (@($cands | Where-Object { $_.Name -eq $PersonalName }).Count -eq 0) { $pl += ' - 아직 없음, 처음 병합할 때 만들어짐' }
    $list.Add([pscustomobject]@{ Name = $PersonalName; Key = 'personal'; Label = $pl })
    foreach ($c in $cands) {
        if ($c.Name -eq $MainName -or $c.Name -eq $PersonalName) { continue }
        $list.Add([pscustomobject]@{ Name = $c.Name; Key = $c.Name; Label = "$($c.Title) ($($c.Name) $($c.Version))" })
    }
    if ($list.Count -le 1) {
        Write-Host '작업 중인 모드 폴더에 고를 수 있는 번역 모드가 개인용 번역뿐입니다.'
        Write-Host '직접 만든 번역 모드에 병합하려면 그 모드 폴더를 "작업 중인 모드" 폴더에 넣으세요.'
        Write-Host '(폴더 이름이 info.json의 name과 같고, 안에 locale\ko 폴더가 있어야 합니다)'
        Write-Host ''
        return
    }
    Write-Host '작업 대상 (작업 중인 모드 폴더의 번역 모드)'
    for ($i = 0; $i -lt $list.Count; $i++) {
        $mk = ''; if ($list[$i].Name -eq $SuppName) { $mk = '   <- 지금' }
        Write-Opt ("  {0}  {1}{2}" -f ($i + 1), $list[$i].Label, $mk)
    }
    $a = ([string](Read-Host '번호를 고르세요 (그 외: 그대로)')).Trim()
    Write-Host ''
    $k = 0
    if (-not [int]::TryParse($a, [ref]$k) -or $k -lt 1 -or $k -gt $list.Count) { Write-Host '바꾸지 않았습니다.'; Write-Host ''; return }
    $set = Load-Settings
    $set['작업대상'] = $list[$k - 1].Key
    Save-Settings $set
    Set-TargetMod ''
    Write-Host "작업 대상을 바꿨습니다: $SuppTitle" -ForegroundColor Green
    Write-Host '설정 6~12(작업 대상별 설정)은 작업 대상마다 따로 저장됩니다.'
    Write-Host ''
}

function Main {
    Write-Host "=== 모드 번역 도우미 $ToolVersion ===" -ForegroundColor Cyan
    Update-Shortcut '모드 번역 도우미' $HelperIcon

    try { Set-TargetMod '' } catch { }

    # 끌어다 놓은 것: mods 폴더/팩토리오 폴더면 추출, 모드 폴더/zip이면 추출 또는 번역 가져오기
    $drop = $env:LOC_ARG
    if ($drop) {
        if (-not (Test-Path -LiteralPath $drop)) { throw "끌어다 놓은 경로를 찾을 수 없습니다: $drop" }
        if ((Test-Path -LiteralPath $drop -PathType Container) -and (Test-Path -LiteralPath (Join-Path $drop '.병합정보.txt'))) {
            throw "추출 결과 폴더는 끌어다 놓지 않아도 됩니다.`n보관된 폴더의 번역을 병합하려면 그 폴더를 도구 폴더로 옮겨 이름을 untranslated로 바꾼 뒤 2(병합)를 고르세요."
        }
        $dm = Get-DroppedMod $drop
        if ($dm -eq $null) { Start-Timer; Invoke-Extract $drop; Show-Elapsed; return }
        Write-Host "끌어다 놓은 모드: $($dm.Name) $($dm.Version)"
        Write-Host ''
        Write-Opt '  1  이 모드만 추출'
        Write-Opt '  2  이 모드의 한국어 번역 가져오기 (번역 모드일 때)'
        $a = ([string](Read-Host '번호를 고르세요 (Enter: 1, 그 외: 취소)')).Trim()
        Write-Host ''
        if ($a -eq '' -or $a -eq '1') { Start-Timer; Invoke-Extract $drop; Show-Elapsed; return }
        if ($a -ne '2') { Write-Host '취소했습니다.'; return }
        Start-Timer; Invoke-MergeThenAsk $drop $true; Show-Elapsed
        return
    }

    # 4~6(관리 메뉴)은 마치면 메인 메뉴로 돌아옴
    while ($true) {
        try { Set-TargetMod '' } catch { }
        $cur = '(아직 없음)'
        try {
            $ip = Join-Path (Join-Path (Get-WorkDir) $SuppName) 'info.json'
            if (Test-Path -LiteralPath $ip) { $cur = [string]((Read-TextUtf8 $ip) | ConvertFrom-Json).version }
        } catch { }

        # 번역 대기 중인 파일 수 (추출 결과 폴더)
        $untr = Join-Path $ToolDir 'untranslated'
        $pending = 0; $reclass = 0
        $metaPath = Join-Path $untr '.병합정보.txt'
        if (Test-Path -LiteralPath $metaPath) {
            # 추출 때 만든 파일 중 지금 남아 있는 것만 셈
            foreach ($line in [IO.File]::ReadAllLines($metaPath, [Text.Encoding]::UTF8)) {
                $p = $line.Split([char[]]@($US))
                if ($p[0] -ceq 'F' -and $p.Count -ge 2 -and (Test-Path -LiteralPath (Join-Path $untr $p[1]))) { $pending++ }
                elseif ($p[0] -ceq 'R' -and $p.Count -ge 2 -and $p[1] -eq $SuppName) { $reclass++ }
            }
        }
        $def = '1'; if ($pending + $reclass -gt 0) { $def = '2' }

        $tt = $SuppTitle; if ($IsPersonal -and (Test-MainExists)) { $tt += ' (점검용)' }
        Write-Host "작업 중인 모드: $tt  버전: $cur"
        $pw = @()
        if ($pending -gt 0) { $pw += "untranslated 폴더에 파일 ${pending}개" }
        if ($reclass -gt 0) { $pw += "조건부로 옮길 기존 번역 ${reclass}개" }
        if ($pw.Count -gt 0) { Write-Host ('번역 대기: ' + ($pw -join ', ')) }
        else { Write-Host '번역 대기: 없음' }
        Write-Host ''
        Write-Opt '  1  추출 (번역이 없는 문구 찾기)'
        Write-Opt '  2  병합 (작업 중인 모드에 넣기)'
        Write-Opt '  3  모드 파일 만들기 (mods 폴더에 zip 만들기)'
        Write-Host ''
        Write-Opt '  4  버전 · 체인지로그 관리'
        Write-Opt "  5  작업 대상 바꾸기 (현재: $TargetLabel)"
        Write-Opt "  6  설정 (현재: $(Get-SettingsSummary))"
        Write-Host ''
        $sel = ([string](Read-Host "번호를 고르세요 (Enter: $def, 그 외: 끝내기)")).Trim()
        if ($sel -eq '') { $sel = $def }
        Write-Host ''
        switch ($sel) {
            '1' { Start-Timer; Invoke-Extract ''; Show-Elapsed; return }
            '2' { Start-Timer; Invoke-MergeThenAsk $untr $false; Show-Elapsed; return }
            '3' { Start-Timer; Invoke-Build; Show-Elapsed; return }
            '4' { Invoke-VersionMenu }
            '5' { Invoke-ChooseTarget }
            '6' { Invoke-Settings; Write-Host '' }
            default { Write-Host '끝냈습니다.'; return }
        }
    }
}

try { Main } catch {
    Write-Host ''
    Write-Host "[오류] $($_.Exception.Message)" -ForegroundColor Red
    if ($_.InvocationInfo -and $_.InvocationInfo.Line) { Write-Host ("  위치: {0}번째 줄: {1}" -f $_.InvocationInfo.ScriptLineNumber, $_.InvocationInfo.Line.Trim()) -ForegroundColor DarkGray }
    try { Show-Elapsed } catch { }
}
