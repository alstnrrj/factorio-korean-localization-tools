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

# ===== 한글화 번역 사전 - 사전 만들기 =====
# 영어 원문 -> 한국어 번역 대응을 모아 번역사전 폴더에 저장합니다.
# 번역 키는 영어와 한국어를 짝짓는 데만 쓰고 사전에는 저장하지 않습니다.

$ErrorActionPreference = 'Stop'
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$ToolVersion = '1.3'
$SuppName = 'korean-translation-supplement'
$PersonalName = 'korean-translation-supplement-personal'
$SklName = 'SimpleKoreanLocale'
$ToolDir = Split-Path -Parent $env:LOC_SCRIPT
$DictDir = Join-Path $ToolDir '번역사전'
$DictData = Join-Path $DictDir '.데이터'   # 도구가 읽는 파일 (사전, 충돌 목록, 버전, 사용한 모드)
$DictDataFiles = @('glossary.json', 'glossary_conflicts.json', '사용한 모드.txt', '사전 버전.txt')

# 예전 위치(번역사전 폴더 바로 아래)의 도구용 파일을 .데이터로 옮김
function Move-DictData {
    if (-not (Test-Path -LiteralPath $DictData)) { New-Item -ItemType Directory -Path $DictData -Force | Out-Null }
    foreach ($fn in $DictDataFiles) {
        $old = Join-Path $DictDir $fn
        if (-not (Test-Path -LiteralPath $old)) { continue }
        $new = Join-Path $DictData $fn
        try {
            if (Test-Path -LiteralPath $new) { Remove-Item -LiteralPath $old -Force -ErrorAction Stop }
            else { Move-Item -LiteralPath $old -Destination $new -ErrorAction Stop }
        } catch { Write-Host "  [경고] $fn 을(를) .데이터 폴더로 옮기지 못했습니다: $($_.Exception.Message)" -ForegroundColor Yellow }
    }
}
Add-Type -AssemblyName System.IO.Compression.FileSystem

# 이름류 섹션만 사전에 넣음
$Sections = [System.Collections.Generic.HashSet[string]]::new([string[]]@(
    'item-name', 'entity-name', 'technology-name', 'fluid-name', 'recipe-name',
    'equipment-name', 'tile-name', 'item-group-name', 'virtual-signal-name', 'space-location-name'
), [StringComparer]::Ordinal)
$OfficialMods = @('core', 'base', 'space-age', 'quality', 'elevated-rails', 'recycler')

# 우선순위 (게임에서 보이는 순서): 직접 지정 > 공식 > 개인용 번역 > 한글화 보충 > SimpleKoreanLocale > 모드 자체 번역
# 받은 사전(다른 사람이 배포한 사전): 기본은 내 번역보다 아래 (받은 사전의 확정 번역 > 받은 사전 번역)
# 실행할 때 "받은 사전 우선"을 고르면 내 확정 번역 바로 아래로 올라감
$Priority = @{ 'manual' = 5; 'rule-manual' = 5; 'official' = 4; 'rule' = 4; 'personal' = 3.5; 'supplement' = 3; 'skl' = 2; 'mod' = 1; 'recv-manual' = 0.6; 'recv' = 0.5 }

$RefRe = New-Object regex '__[A-Z]+__|__\d+__'           # __ENTITY__xxx__, __1__ 같은 조합형
$NewlineRe = New-Object regex '\\n'                       # 줄바꿈이 있는 긴 문장
$TagRe = New-Object regex '\[[a-z-]+=[^\]]*\]|\[/[a-z-]+\]' # [color=..] [/color] 같은 서식 태그 (지우고 사용)
$HangulRe = New-Object regex '[가-힣]'                     # 한글이 없는 번역(영어 그대로 둔 것)
$MkRe = New-Object regex '^(.*\S)\s+(MK\s*\d+)$', 'IgnoreCase'
$Ord = [StringComparer]::Ordinal

function Read-TextUtf8([string]$Path) {
    return [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)
}

function Write-TextUtf8([string]$Path, [string]$Text) {
    [IO.File]::WriteAllText($Path, $Text, $Utf8NoBom)
}

function New-Dict { return ,(New-Object 'System.Collections.Generic.Dictionary[string,string]') }

# cfg -> 이름류 섹션의 "섹션.키" -> 값 (앞뒤 공백 제거)
function Parse-NameCfg([string]$Text, $Into) {
    $section = ''
    foreach ($raw in ($Text.TrimStart([char]0xFEFF) -split "`r?`n")) {
        $s = $raw.Trim()
        if ($s.Length -eq 0) { continue }
        $c = $s[0]
        if ($c -eq ';' -or $c -eq '#') { continue }
        if ($c -eq '[' -and $s.EndsWith(']')) { $section = $s.Substring(1, $s.Length - 2).Trim(); continue }
        if (-not $Sections.Contains($section)) { continue }
        $eq = $s.IndexOf('=')
        if ($eq -lt 0) { continue }
        $Into[$section + [char]0x1F + $s.Substring(0, $eq).Trim()] = $s.Substring($eq + 1).Trim()
    }
}

function Read-EntryText($Entry) {
    $st = $Entry.Open()
    try {
        $r = New-Object IO.StreamReader($st, [Text.Encoding]::UTF8, $true)
        try { return $r.ReadToEnd() } finally { $r.Dispose() }
    } finally { $st.Dispose() }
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
        return [pscustomobject]@{ Name = [string]$json.name; Version = [string]$json.version; Title = [string]$json.title; Path = $Path; IsZip = $true; Prefix = $prefix }
    } finally { $zip.Dispose() }
}

function Read-DirMod([string]$Path) {
    $info = Join-Path $Path 'info.json'
    if (-not (Test-Path -LiteralPath $info)) { return $null }
    $json = (Read-TextUtf8 $info) | ConvertFrom-Json
    if (-not $json.name) { return $null }
    return [pscustomobject]@{ Name = [string]$json.name; Version = [string]$json.version; Title = [string]$json.title; Path = $Path; IsZip = $false; Prefix = '' }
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

# 로케일 파일 목록 (파일 이름 순서는 대소문자 구분 정렬로 고정)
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
    $arr = $out.ToArray()
    $keys = [string[]]($arr | ForEach-Object { $_.File + '.cfg' })
    if ($arr.Count -gt 1) { [Array]::Sort($keys, $arr, $Ord) }
    return ,$arr
}

function Merge-Locale($Files) {
    $d = New-Dict
    foreach ($f in $Files) { Parse-NameCfg $f.Text $d }
    return ,$d
}

# 번역 파일 이름에서 대상 모드 찾기 (예: Krastorio2_2.1.2.cfg -> Krastorio2)
function Get-ModFromFile([string]$FileBase, $Known) {
    $b = $FileBase.TrimStart('_')
    foreach ($c in @($FileBase, $b, ($b -replace '_\d+(\.\d+)*$', ''))) {
        if ($c.Length -gt 0 -and $Known.ContainsKey($c)) { return $c }
    }
    return $null
}

function Resolve-Paths([string]$DropArg) {
    $modsDir = $null; $dataDir = $null
    if ($DropArg) {
        foreach ($c in @($DropArg, (Join-Path $DropArg 'mods'))) {
            if (Test-Path -LiteralPath (Join-Path $c 'mod-list.json')) { $modsDir = (Resolve-Path -LiteralPath $c).ProviderPath; break }
        }
        foreach ($c in @((Join-Path $DropArg 'data'), $DropArg)) {
            if (Test-Path -LiteralPath (Join-Path $c 'base\locale')) { $dataDir = (Resolve-Path -LiteralPath $c).ProviderPath; break }
        }
        if (-not $modsDir -and -not $dataDir) { throw "끌어다 놓은 폴더에서 mods 폴더나 팩토리오 data 폴더를 찾지 못했습니다: $DropArg" }
    }
    if (-not $modsDir) {
        $def = Join-Path $env:APPDATA 'Factorio\mods'
        if (-not (Test-Path -LiteralPath (Join-Path $def 'mod-list.json'))) {
            throw "기본 mods 폴더를 찾지 못했습니다: $def`n팩토리오 mods 폴더를 이 파일 위에 끌어다 놓아 실행하세요."
        }
        $modsDir = $def
    }
    if (-not $dataDir) { $dataDir = Find-DataDir }
    return @($modsDir, $dataDir)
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

# 서식 태그를 지우고 공백 정리
function Strip-Tags([string]$t) {
    return ([regex]::Replace($TagRe.Replace($t, ''), '\s{2,}', ' ')).Trim()
}

# 모드 번역 도우미의 원문 기록 찾기: 이 폴더, 또는 같은 상위 폴더 안의 다른 도구 폴더
function Find-Snapshot {
    $rel = '.데이터\원문스냅샷.txt'
    $own = Join-Path $ToolDir $rel
    if (Test-Path -LiteralPath $own) { return $own }
    $parent = Split-Path -Parent $ToolDir
    if ($parent) {
        foreach ($d in (Get-ChildItem -LiteralPath $parent -Directory -ErrorAction SilentlyContinue)) {
            if ($d.FullName -eq $ToolDir) { continue }
            $p = Join-Path $d.FullName $rel
            if (Test-Path -LiteralPath $p) { return $p }
        }
    }
    return $null
}

# 모드 번역 도우미의 원문 스냅샷: 모드 -> "섹션.키" -> 번역 당시 영어
function Load-Snapshot([string]$Path) {
    $snap = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
    if (-not (Test-Path -LiteralPath $Path)) { return ,$snap }
    foreach ($line in [IO.File]::ReadAllLines($Path, [Text.Encoding]::UTF8)) {
        $p = $line.Split([char[]]@([char]0x1F), 3)
        if ($p.Count -lt 3) { continue }
        if (-not $snap.ContainsKey($p[0])) { $snap[$p[0]] = New-Dict }
        $snap[$p[0]][$p[1]] = $p[2]
    }
    return ,$snap
}

# 모드 번역 도우미 설정의 "추출할 모드"가 모든 모드인지 (설정 1번, 대상=all). 찾지 못하면 활성화된 모드만
function Test-HelperAllMods {
    $rel = '.데이터\설정.txt'
    $cands = New-Object System.Collections.Generic.List[string]
    $cands.Add((Join-Path $ToolDir $rel))
    $parent = Split-Path -Parent $ToolDir
    if ($parent) {
        foreach ($d in (Get-ChildItem -LiteralPath $parent -Directory -ErrorAction SilentlyContinue)) {
            if ($d.FullName -ne $ToolDir) { $cands.Add((Join-Path $d.FullName $rel)) }
        }
    }
    foreach ($p in $cands) {
        if (-not (Test-Path -LiteralPath $p)) { continue }
        foreach ($line in [IO.File]::ReadAllLines($p, [Text.Encoding]::UTF8)) {
            $i = $line.IndexOf('=')
            if ($i -gt 0 -and $line.Substring(0, $i).Trim() -eq '대상') { return ($line.Substring($i + 1).Trim() -eq 'all') }
        }
        return $false
    }
    return $false
}

function Load-Manual([string]$Path) {
    $list = New-Object System.Collections.Generic.List[object]
    if (-not (Test-Path -LiteralPath $Path)) {
        Write-TextUtf8 $Path "{`n}`n"
        return ,$list
    }
    $text = (Read-TextUtf8 $Path).TrimStart([char]0xFEFF)
    if ($text.Trim().Length -eq 0) { return ,$list }
    try { $obj = $text | ConvertFrom-Json } catch { throw "glossary_manual.json 형식이 잘못되었습니다: $($_.Exception.Message)" }
    foreach ($p in $obj.PSObject.Properties) {
        $list.Add([pscustomobject]@{ En = [string]$p.Name; Ko = [string]$p.Value })
    }
    return ,$list
}

# 받은 사전 폴더의 사전들: 받은 사전\<이름>\glossary.json, glossary_manual.json
function Load-Received([string]$Dir) {
    $list = New-Object System.Collections.Generic.List[object]
    if (-not (Test-Path -LiteralPath $Dir)) { return ,$list }
    $subs = @(Get-ChildItem -LiteralPath $Dir -Directory -ErrorAction SilentlyContinue | Sort-Object Name)
    foreach ($d in $subs) {
        $label = '받은 사전 ' + $d.Name
        $count = 0
        foreach ($fn in @('glossary_manual.json', 'glossary.json')) {
            $fp = Join-Path $d.FullName $fn
            if (-not (Test-Path -LiteralPath $fp)) { continue }
            $text = (Read-TextUtf8 $fp).TrimStart([char]0xFEFF)
            if ($text.Trim().Length -eq 0) { continue }
            try { $obj = $text | ConvertFrom-Json } catch {
                Write-Host "  [경고] $label\$fn 형식이 잘못되어 건너뜁니다." -ForegroundColor Yellow
                continue
            }
            $kind = if ($fn -eq 'glossary_manual.json') { 'recv-manual' } else { 'recv' }
            foreach ($p in $obj.PSObject.Properties) {
                $ko = if ($p.Value -is [string]) { [string]$p.Value } else { [string]$p.Value.ko }
                if (-not $p.Name -or -not $ko) { continue }
                $list.Add([pscustomobject]@{ En = [string]$p.Name; Ko = $ko; Kind = $kind; Label = $label; Section = '' })
                $count++
            }
        }
        if ($count -gt 0) { Write-Host "받은 사전: $($d.Name) (${count}개)" }
    }
    return ,$list
}

# JSON 문자열 (한글은 그대로, 따옴표·역슬래시·제어 문자만 이스케이프)
function Json-Str([string]$s) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('"')
    foreach ($ch in $s.ToCharArray()) {
        switch ([int]$ch) {
            34 { [void]$sb.Append('\"') }
            92 { [void]$sb.Append('\\') }
            10 { [void]$sb.Append('\n') }
            13 { [void]$sb.Append('\r') }
            9  { [void]$sb.Append('\t') }
            8  { [void]$sb.Append('\b') }
            12 { [void]$sb.Append('\f') }
            default {
                if ([int]$ch -lt 32) { [void]$sb.Append(('\u{0:x4}' -f [int]$ch)) } else { [void]$sb.Append($ch) }
            }
        }
    }
    [void]$sb.Append('"')
    return $sb.ToString()
}

function Json-StrList($Items, [string]$Indent) {
    if ($Items.Count -eq 0) { return '[]' }
    $parts = @($Items | ForEach-Object { $Indent + '  ' + (Json-Str $_) })
    return "[`n" + ($parts -join ",`n") + "`n" + $Indent + ']'
}

function Norm-Ko([string]$t) { return ([regex]::Replace($t, '\s+', '')).ToLowerInvariant() }

# 출처 이름 목록: 우선순위가 높은 출처부터, 같으면 이름순(대소문자 구분)
function Get-Labels($Srcs) {
    $labels = New-Object System.Collections.Generic.List[string]
    $sortKeys = New-Object System.Collections.Generic.List[string]
    foreach ($s in $Srcs) {
        $x = $s.Split('|', 2)
        $labels.Add($x[1]); $sortKeys.Add([string](9 - $Priority[$x[0]]) + [char]9 + $x[1])
    }
    $la = $labels.ToArray(); $ka = $sortKeys.ToArray()
    if ($la.Count -gt 1) { [Array]::Sort($ka, $la, $Ord) }
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($l in $la) { if (-not $out.Contains($l)) { $out.Add($l) } }
    return ,$out
}

# 후보 설명: "출처 / 섹션"
function Format-Where($Cand) {
    $where = ((Get-Labels $Cand.Srcs) -join ', ')
    $secs = [string[]]@($Cand.Secs)
    if ($secs.Count -gt 1) { [Array]::Sort($secs, $Ord) }
    if ($secs.Count -gt 0) { $where += ' / ' + ($secs -join ', ') }
    elseif ($Cand.Srcs | Where-Object { $_ -like 'rule*' }) { $where += ' / MK 꼬리말 규칙' }
    return $where
}

function New-Cand {
    return [pscustomobject]@{
        Srcs = [System.Collections.Generic.HashSet[string]]::new($Ord)
        Secs = [System.Collections.Generic.HashSet[string]]::new($Ord)
    }
}

# 영어 원문별로 묶어 번역 하나를 고름
function Build-Result($BasePairs, $Manual) {
    $pairs = New-Object System.Collections.Generic.List[object]
    foreach ($p in $BasePairs) { $pairs.Add($p) }
    foreach ($mm in $Manual) { $pairs.Add([pscustomobject]@{ En = $mm.En; Ko = $mm.Ko; Kind = 'manual'; Label = 'manual'; Section = '' }) }

    $terms = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    $display = New-Dict
    foreach ($p in $pairs) {
        $n = $p.En.ToLowerInvariant()
        if (-not $display.ContainsKey($n)) { $display[$n] = $p.En }
        if (-not $terms.ContainsKey($n)) { $terms[$n] = New-Object 'System.Collections.Generic.Dictionary[string,object]' }
        $cands = $terms[$n]
        if (-not $cands.ContainsKey($p.Ko)) { $cands[$p.Ko] = New-Cand }
        [void]$cands[$p.Ko].Srcs.Add($p.Kind + '|' + $p.Label)
        if ($p.Section) { [void]$cands[$p.Ko].Secs.Add($p.Section) }
    }

    # MK 꼬리말 규칙의 기준 번역: 직접 지정 > 공식
    $baseMap = @{}
    foreach ($want in @('manual', 'official')) {
        foreach ($p in $pairs) {
            if ($p.Kind -ne $want) { continue }
            $bk = $p.En.ToLowerInvariant()
            if (-not $baseMap.ContainsKey($bk)) { $baseMap[$bk] = [pscustomobject]@{ Ko = $p.Ko; Label = $p.Label; Kind = $p.Kind } }
        }
    }

    $keys = [string[]]@($terms.Keys)
    [Array]::Sort($keys, $Ord)
    $list = New-Object System.Collections.Generic.List[object]
    $conflictCount = 0
    foreach ($n in $keys) {
        $cands = $terms[$n]
        $disp = $display[$n]

        $m = $MkRe.Match($disp)
        if ($m.Success -and $baseMap.ContainsKey($m.Groups[1].Value.ToLowerInvariant())) {
            $b = $baseMap[$m.Groups[1].Value.ToLowerInvariant()]
            $exp = $b.Ko + ' ' + $m.Groups[2].Value
            $blockers = if ($b.Kind -eq 'manual') { @('manual') } else { @('manual', 'official') }
            $blocked = $false
            foreach ($c in $cands.Values) { foreach ($s in $c.Srcs) { if ($blockers -contains $s.Split('|')[0]) { $blocked = $true } } }
            if (-not $blocked) {
                $rk = if ($b.Kind -eq 'manual') { 'rule-manual' } else { 'rule' }
                $hit = $null
                foreach ($kv in $cands.Keys) { if ((Norm-Ko $kv) -eq (Norm-Ko $exp)) { $hit = $kv; break } }
                if ($hit -eq $null) { $cands[$exp] = New-Cand; $hit = $exp }
                [void]$cands[$hit].Srcs.Add($rk + '|' + $b.Label)
            }
        }

        $ranked = New-Object System.Collections.Generic.List[object]
        $idx = 0
        foreach ($kv in $cands.GetEnumerator()) {
            $kinds = @($kv.Value.Srcs | ForEach-Object { $_.Split('|')[0] })
            $maxP = ($kinds | ForEach-Object { $Priority[$_] } | Measure-Object -Maximum).Maximum
            $score = 0
            if ($kinds -contains 'manual') { $score += 10000 }
            if ($kinds -contains 'rule-manual') { $score += 1000 }
            if ($kinds -contains 'official') { $score += 100 }
            if ($kinds -contains 'rule') { $score += 10 }
            if ($script:RecvFirst) {
                if ($kinds -contains 'recv-manual') { $score += 600 }
                if ($kinds -contains 'recv') { $score += 500 }
            }
            $score += $maxP
            $ranked.Add([pscustomobject]@{ Ko = $kv.Key; Score = $score; Idx = $idx; Srcs = $kv.Value.Srcs; Secs = $kv.Value.Secs; Kinds = $kinds })
            $idx++
        }
        $ranked = @($ranked | Sort-Object @{ Expression = { $_.Score }; Descending = $true }, @{ Expression = { $_.Idx }; Ascending = $true })
        $best = $ranked[0]
        $confirmed = ($best.Kinds -contains 'manual') -or ($best.Kinds -contains 'rule-manual')
        # 충돌: 내 번역끼리 다를 때만 (받은 사전 번역은 내 번역이 없을 때만 셈)
        $own = 0
        foreach ($r in $ranked) { foreach ($k in $r.Kinds) { if (-not $k.StartsWith('recv')) { $own++; break } } }
        $conflict = if ($own -gt 0) { $own -gt 1 } else { $ranked.Count -gt 1 }
        if ($conflict) { $conflictCount++ }
        $list.Add([pscustomobject]@{ Disp = $disp; Ranked = $ranked; Best = $best; Confirmed = $confirmed; Conflict = $conflict })
    }
    return [pscustomobject]@{ Terms = $list; ConflictCount = $conflictCount }
}

# 사람이 보기 위한 사전 (번역사전.html)
$ViewHtml = @'
<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>번역 사전</title>
<style>
:root{--bg:#fafaf9;--fg:#1c1917;--muted:#78716c;--line:#e7e5e4;--card:#fff;--ok:#15803d;--hl:#fef08a}
@media (prefers-color-scheme:dark){:root{--bg:#1c1917;--fg:#f5f5f4;--muted:#a8a29e;--line:#3f3a36;--card:#292524;--ok:#4ade80;--hl:#854d0e}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--fg);font:14px/1.5 "Malgun Gothic","Apple SD Gothic Neo",system-ui,sans-serif}
header{position:sticky;top:0;z-index:2;background:var(--bg);border-bottom:1px solid var(--line);padding:14px 16px 12px}
h1{font-size:18px;margin:0}
.sub{color:var(--muted);font-size:12px;margin:2px 0 10px}
.bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
input,select{font:inherit;color:var(--fg);background:var(--card);border:1px solid var(--line);border-radius:6px;padding:7px 10px}
input{flex:1 1 260px;min-width:0}
.count{color:var(--muted);font-size:12px;margin-left:auto}
main{padding:0 16px 32px}
table{width:100%;border-collapse:collapse}
th{position:sticky;top:var(--hh,108px);background:var(--bg);color:var(--muted);font-weight:600;font-size:12px;text-align:left;padding:8px;border-bottom:1px solid var(--line)}
td{padding:7px 8px;border-bottom:1px solid var(--line);vertical-align:top;word-break:break-word}
td:first-child{width:38%}
.src{color:var(--muted);font-size:12px;width:24%}
.alt{color:var(--muted);font-size:12px;margin-top:2px}
.ok{color:var(--ok);font-size:12px;font-weight:600;margin-left:6px;white-space:nowrap}
mark{background:var(--hl);color:inherit;border-radius:2px}
.empty{color:var(--muted);padding:24px 8px}
@media (max-width:600px){td:first-child{width:auto}.src{display:none}th:last-child{display:none}}
</style>
</head>
<body>
<header id="hd">
<h1>번역 사전</h1>
<div class="sub">__INFO__</div>
<div class="bar">
<input id="q" type="search" placeholder="영어나 한국어로 검색" autofocus>
<select id="f">
<option value="">모든 출처</option>
<option value="manual">확정 (직접 지정)</option>
<option value="official">공식</option>
<option value="personal">개인용 번역</option>
<option value="supplement">한글화 보충</option>
<option value="skl">SimpleKoreanLocale</option>
<option value="mod">모드 자체 번역</option>
<option value="recv">받은 사전</option>
<option value="alt">다른 후보가 있던 것</option>
</select>
<span class="count" id="n"></span>
</div>
</header>
<main>
<table><thead><tr><th>영어</th><th>한국어</th><th>출처</th></tr></thead><tbody id="tb"></tbody></table>
<div class="empty" id="empty" hidden>찾는 용어가 없습니다.</div>
</main>
<script>
const D=__DATA__;
const q=document.getElementById('q'),f=document.getElementById('f'),tb=document.getElementById('tb'),n=document.getElementById('n'),em=document.getElementById('empty');
const esc=s=>s.replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
function hl(s,t){if(!t)return esc(s);const i=s.toLowerCase().indexOf(t);if(i<0)return esc(s);return esc(s.slice(0,i))+'<mark>'+esc(s.slice(i,i+t.length))+'</mark>'+esc(s.slice(i+t.length));}
function render(){
const t=q.value.trim().toLowerCase(),k=f.value,out=[];
for(const r of D){
if(k==='alt'){if(!r[5].length)continue}else if(k&&!r[3].includes(k))continue;
if(t&&r[0].toLowerCase().indexOf(t)<0&&r[1].toLowerCase().indexOf(t)<0)continue;
out.push('<tr><td>'+hl(r[0],t)+'</td><td>'+hl(r[1],t)+(r[4]?'<span class="ok">확정</span>':'')+(r[5].length?'<div class="alt">다른 후보: '+r[5].map(esc).join(', ')+'</div>':'')+'</td><td class="src">'+esc(r[2])+'</td></tr>');
}
tb.innerHTML=out.join('');n.textContent=out.length+'개';em.hidden=out.length>0;
}
let tm;q.addEventListener('input',()=>{clearTimeout(tm);tm=setTimeout(render,80)});f.addEventListener('change',render);
const fix=()=>document.documentElement.style.setProperty('--hh',document.getElementById('hd').offsetHeight+'px');
addEventListener('resize',fix);fix();render();
</script>
</body>
</html>
'@

function Csv-Field([string]$v) { return '"' + $v.Replace('"', '""') + '"' }

# 대표 출처 종류 (화면 필터용)
function Get-Kinds($Srcs) {
    $set = New-Object System.Collections.Generic.List[string]
    foreach ($s in $Srcs) {
        $k = $s.Split('|')[0]
        if ($k -eq 'rule-manual') { $k = 'manual' } elseif ($k -eq 'rule') { $k = 'official' } elseif ($k -like 'recv*') { $k = 'recv' }
        if (-not $set.Contains($k)) { $set.Add($k) }
    }
    return ,$set
}

function Write-Outputs($Res) {
    $csv = New-Object System.Text.StringBuilder
    [void]$csv.Append("영어,한국어,출처,확정,다른 후보`r`n")
    $rows = New-Object System.Collections.Generic.List[string]
    $confirmedCount = 0
    $gOut = New-Object System.Collections.Generic.List[string]
    $cOut = New-Object System.Collections.Generic.List[string]
    $txt = New-Object System.Text.StringBuilder
    $openCount = 0; $doneCount = 0
    foreach ($t in $Res.Terms) {
        $best = $t.Best
        $gOut.Add('  ' + (Json-Str $t.Disp) + ": {`n    `"ko`": " + (Json-Str $best.Ko) + ",`n    `"source`": " + (Json-StrList (Get-Labels $best.Srcs) '    ') + "`n  }")

        $srcText = (Get-Labels $best.Srcs) -join ', '
        $alts = @($t.Ranked | Select-Object -Skip 1 | ForEach-Object { $_.Ko })
        if ($t.Confirmed) { $confirmedCount++ }
        [void]$csv.Append((Csv-Field $t.Disp)).Append(',').Append((Csv-Field $best.Ko)).Append(',').Append((Csv-Field $srcText)).Append(',')
        [void]$csv.Append($(if ($t.Confirmed) { 'O' } else { '' })).Append(',').Append((Csv-Field ($alts -join ' / '))).Append("`r`n")
        $kinds = @((Get-Kinds $best.Srcs) | ForEach-Object { Json-Str $_ }) -join ','
        $altJs = @($alts | ForEach-Object { Json-Str $_ }) -join ','
        $rows.Add('[' + (Json-Str $t.Disp) + ',' + (Json-Str $best.Ko) + ',' + (Json-Str $srcText) + ',[' + $kinds + '],' + $(if ($t.Confirmed) { '1' } else { '0' }) + ',[' + $altJs + ']]')

        if (-not $t.Conflict) { continue }

        $cl = New-Object System.Collections.Generic.List[string]
        foreach ($r in $t.Ranked) {
            $cl.Add("      {`n        `"ko`": " + (Json-Str $r.Ko) + ",`n        `"source`": " + (Json-StrList (Get-Labels $r.Srcs) '        ') + "`n      }")
        }
        $cOut.Add('  ' + (Json-Str $t.Disp) + ": {`n    `"chosen`": " + (Json-Str $best.Ko) + ",`n    `"candidates`": [`n" + ($cl -join ",`n") + "`n    ]`n  }")

        if ($t.Confirmed) { $doneCount++; continue }
        $openCount++
        [void]$txt.Append($t.Disp).Append("`r`n  채택: ").Append($best.Ko).Append("`r`n")
        foreach ($r in $t.Ranked) { [void]$txt.Append('  - ').Append($r.Ko).Append('  (').Append((Format-Where $r)).Append(")`r`n") }
        [void]$txt.Append("`r`n")
    }

    $gJson = if ($gOut.Count -eq 0) { '{}' } else { "{`n" + ($gOut -join ",`n") + "`n}" }
    $cJson = if ($cOut.Count -eq 0) { '{}' } else { "{`n" + ($cOut -join ",`n") + "`n}" }
    $ver = Update-DictHistory $Res
    if (-not (Test-Path -LiteralPath $DictData)) { New-Item -ItemType Directory -Path $DictData -Force | Out-Null }
    Write-TextUtf8 (Join-Path $DictData 'glossary.json') $gJson
    Write-TextUtf8 (Join-Path $DictData 'glossary_conflicts.json') $cJson

    # 엑셀에서 한글이 깨지지 않도록 BOM 포함
    [IO.File]::WriteAllText((Join-Path $DictDir '번역사전.csv'), $csv.ToString(), (New-Object System.Text.UTF8Encoding($true)))
    $info = "버전 $ver · 용어 $($Res.Terms.Count)개 · 확정 ${confirmedCount}개 · $(Get-Date -Format 'yyyy-MM-dd HH:mm') 기준"
    $data = ('[' + ($rows -join ",`n") + ']').Replace('</', '<\/')
    Write-TextUtf8 (Join-Path $DictDir '번역사전.html') ($ViewHtml.Replace('__INFO__', $info).Replace('__DATA__', $data))

    $head = New-Object System.Text.StringBuilder
    [void]$head.Append("번역 사전 충돌 목록 ($(Get-Date -Format 'yyyy-MM-dd HH:mm'))`r`n")
    [void]$head.Append("같은 영어 원문을 출처나 섹션마다 다르게 번역한 항목 중 아직 확정하지 않은 것입니다.`r`n")
    [void]$head.Append("미확정: ${openCount}개 / 확정: ${doneCount}개 (확정한 번역은 glossary_manual.json에 있습니다)`r`n")
    [void]$head.Append("확정하려면 사전만들기.bat을 실행하고 마지막 질문에 Y를 누르세요.`r`n")
    [void]$head.Append("괄호 안: 출처 / 섹션`r`n`r`n")
    if ($openCount -eq 0) { [void]$head.Append("미확정 충돌이 없습니다.`r`n") }
    Write-TextUtf8 (Join-Path $DictDir '충돌목록.txt') ($head.ToString() + $txt.ToString())

    # 사용한 모드 목록 첫 줄에 버전
    $um = Join-Path $DictData '사용한 모드.txt'
    if (Test-Path -LiteralPath $um) {
        $u = Read-TextUtf8 $um
        $u = [regex]::Replace($u, '^■ 이 사전을 만들 때 쓴 모드 \((버전 [^,]+, )?', "■ 이 사전을 만들 때 쓴 모드 (버전 $ver, ")
        Write-TextUtf8 $um $u
    }
    Write-Host "사전 버전: $ver"
}

# 직접 지정 번역 추가/변경 후 바로 저장
function Set-Manual($Manual, [string]$En, [string]$Ko) {
    foreach ($mm in $Manual) {
        if ($mm.En -ieq $En) { $mm.Ko = $Ko; return }
    }
    $Manual.Add([pscustomobject]@{ En = $En; Ko = $Ko })
}

function Save-Manual($Manual, [string]$Path) {
    $lines = @($Manual | ForEach-Object { '  ' + (Json-Str $_.En) + ': ' + (Json-Str $_.Ko) })
    if ($lines.Count -eq 0) { Write-TextUtf8 $Path "{`n}`n"; return }
    Write-TextUtf8 $Path ("{`n" + ($lines -join ",`n") + "`n}`n")
}

# 실행 창에서 미확정 충돌을 하나씩 확정
function Confirm-Conflicts($Open, $Manual, [string]$ManualPath) {
    $changed = 0
    $total = $Open.Count
    for ($i = 0; $i -lt $total; $i++) {
        $t = $Open[$i]
        Write-Host ''
        Write-Host ("[{0}/{1}] {2}" -f ($i + 1), $total, $t.Disp) -ForegroundColor Cyan
        for ($j = 0; $j -lt $t.Ranked.Count; $j++) {
            $r = $t.Ranked[$j]
            $line = "  {0}. {1}  ({2})" -f ($j + 1), $r.Ko, (Format-Where $r)
            if ($j -eq 0) { Write-Host ($line + '  <- 채택') -ForegroundColor Green } else { Write-Host $line }
        }
        while ($true) {
            $inp = [string](Read-Host '번호 선택 / 번역 직접 입력 / Enter: 채택 확정 / s: 건너뛰기 / q: 그만하기')
            $inp = $inp.Trim()
            if ($inp -match '^(s|ㄴ)$') { break }
            if ($inp.Length -eq 0) { $inp = '1' }
            if ($inp -match '^(q|ㅂ)$') {
                Write-Host "그만합니다. 확정 ${changed}개" -ForegroundColor Yellow
                return $changed
            }
            $chosen = $null
            if ($inp -match '^\d+$') {
                $k = [int]$inp
                if ($k -lt 1 -or $k -gt $t.Ranked.Count) { Write-Host "  1~$($t.Ranked.Count) 사이의 번호를 입력하세요." -ForegroundColor Yellow; continue }
                $chosen = $t.Ranked[$k - 1].Ko
            } else {
                $chosen = $inp
            }
            Set-Manual $Manual $t.Disp $chosen
            Save-Manual $Manual $ManualPath
            $changed++
            Write-Host "  확정: $($t.Disp) -> $chosen" -ForegroundColor Green
            break
        }
    }
    Write-Host ''
    Write-Host "모든 미확정 충돌을 확인했습니다. 확정 ${changed}개"
    return $changed
}

$DictIcon = @'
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
rkJggg==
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

# 사전 버전과 변경 내역: 이번 실행을 시작할 때의 사전·확정 번역을 기준으로 비교
function Init-DictHistory {
    $script:PrevGloss = $null; $prevManFromGloss = $null
    $gp = Join-Path $DictData 'glossary.json'
    if (Test-Path -LiteralPath $gp) {
        try {
            $o = (Read-TextUtf8 $gp).TrimStart([char]0xFEFF) | ConvertFrom-Json
            $d = New-Dict; $m = New-Dict
            foreach ($p in $o.PSObject.Properties) {
                $ko = [string]$p.Value.ko
                $d[$p.Name] = $ko
                if (@($p.Value.source) -contains 'manual') { $m[$p.Name] = $ko }
            }
            $script:PrevGloss = $d; $prevManFromGloss = $m
        } catch { }
    }
    $script:VerPath = Join-Path $DictData '사전 버전.txt'
    $script:PrevVer = $null
    if (Test-Path -LiteralPath $script:VerPath) { $script:PrevVer = (Read-TextUtf8 $script:VerPath).Trim().TrimStart([char]0xFEFF) }
    $script:LogPath = Join-Path $DictDir '사전 변경 내역.txt'
    $script:PrevLog = ''
    if (Test-Path -LiteralPath $script:LogPath) { $script:PrevLog = (Read-TextUtf8 $script:LogPath).TrimStart([char]0xFEFF) }
    $script:ManRecPath = Join-Path $ToolDir '.데이터\사전 확정 기록.txt'
    $script:PrevManual = $null
    if (Test-Path -LiteralPath $script:ManRecPath) {
        $pm = New-Dict
        foreach ($line in [IO.File]::ReadAllLines($script:ManRecPath, [Text.Encoding]::UTF8)) {
            $lp = $line.Split([char]0x1F, 2)
            if ($lp.Count -eq 2) { $pm[$lp[0]] = $lp[1] }
        }
        $script:PrevManual = $pm
    } elseif ($prevManFromGloss -ne $null) { $script:PrevManual = $prevManFromGloss }
    $script:NewVer = $null
}

# 지난번과 비교해 바뀐 게 있으면 버전을 올리고 변경 내역을 적음. 이번 사전의 버전을 돌려줌
function Update-DictHistory($Res) {
    $cur = New-Dict
    foreach ($t in $Res.Terms) { $cur[$t.Disp] = $t.Best.Ko }
    $curM = New-Dict
    foreach ($mm in $script:CurManual) { $curM[$mm.En] = $mm.Ko }

    $mCh = New-Object System.Collections.Generic.List[string]
    $mAdd = New-Object System.Collections.Generic.List[string]
    $mDel = New-Object System.Collections.Generic.List[string]
    if ($script:PrevManual -ne $null) {
        foreach ($kv in $curM.GetEnumerator()) {
            $old = $null
            if ($script:PrevManual.TryGetValue($kv.Key, [ref]$old)) { if ($old -cne $kv.Value) { $mCh.Add("$($kv.Key): $old → $($kv.Value)") } }
            else { $mAdd.Add("$($kv.Key): $($kv.Value)") }
        }
        foreach ($kv in $script:PrevManual.GetEnumerator()) { if (-not $curM.ContainsKey($kv.Key)) { $mDel.Add("$($kv.Key): $($kv.Value)") } }
    }
    $tNew = 0; $tGone = 0
    $tCh = New-Object System.Collections.Generic.List[string]
    if ($script:PrevGloss -ne $null) {
        foreach ($kv in $cur.GetEnumerator()) {
            $old = $null
            if ($script:PrevGloss.TryGetValue($kv.Key, [ref]$old)) { if ($old -cne $kv.Value) { $tCh.Add("$($kv.Key): $old → $($kv.Value)") } }
            else { $tNew++ }
        }
        foreach ($k in $script:PrevGloss.Keys) { if (-not $cur.ContainsKey($k)) { $tGone++ } }
    }

    $changed = ($script:PrevGloss -eq $null) -or ($script:PrevVer -eq $null) -or
               ($mCh.Count + $mAdd.Count + $mDel.Count + $tNew + $tGone + $tCh.Count -gt 0)
    if (-not $changed) { return $script:PrevVer }

    if ($script:NewVer -eq $null) {
        $today = Get-Date -Format 'yyyy-MM-dd'
        $n = 1
        if ($script:PrevVer -and $script:PrevVer -match ('^' + [regex]::Escape($today) + '\.(\d+)$')) { $n = [int]$Matches[1] + 1 }
        $script:NewVer = "$today.$n"
    }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("■ $($script:NewVer) ($(Get-Date -Format 'yyyy-MM-dd HH:mm'))`r`n")
    if ($script:PrevGloss -eq $null) {
        [void]$sb.Append("  처음 만든 사전 (용어 $($cur.Count)개)`r`n")
    } else {
        if ($script:PrevManual -ne $null) {
            [void]$sb.Append("  확정 번역: 바뀜 $($mCh.Count)개 / 추가 $($mAdd.Count)개 / 삭제 $($mDel.Count)개`r`n")
            foreach ($x in ($mCh | Sort-Object)) { [void]$sb.Append("    $x`r`n") }
            foreach ($x in ($mAdd | Sort-Object)) { [void]$sb.Append("    (추가) $x`r`n") }
            foreach ($x in ($mDel | Sort-Object)) { [void]$sb.Append("    (삭제) $x`r`n") }
        }
        [void]$sb.Append("  용어: 새로 생김 ${tNew}개 / 빠짐 ${tGone}개 / 번역 바뀜 $($tCh.Count)개 (전체 $($cur.Count)개)`r`n")
        $shown = 0
        foreach ($x in ($tCh | Sort-Object)) {
            if ($shown -ge 50) { [void]$sb.Append("    ... 외 $($tCh.Count - 50)개`r`n"); break }
            [void]$sb.Append("    $x`r`n"); $shown++
        }
    }
    $log = $sb.ToString()
    if ($script:PrevLog.Trim().Length -gt 0) { $log += "`r`n" + $script:PrevLog }
    Write-TextUtf8 $script:LogPath $log
    Write-TextUtf8 $script:VerPath $script:NewVer

    $rd = Split-Path -Parent $script:ManRecPath
    if (-not (Test-Path -LiteralPath $rd)) { New-Item -ItemType Directory -Path $rd -Force | Out-Null }
    $rb = New-Object System.Text.StringBuilder
    foreach ($kv in $curM.GetEnumerator()) { [void]$rb.Append($kv.Key).Append([char]0x1F).Append($kv.Value).Append("`r`n") }
    Write-TextUtf8 $script:ManRecPath $rb.ToString()
    return $script:NewVer
}

# 사전을 만들 때 읽은 모드 목록 (배포용 zip의 읽어보세요.txt에 들어감)
function Write-UsedMods($Off, $Tr, $Mods) {
    $nv = { param($m) if ($m.Version) { "$($m.Name) $($m.Version)" } else { $m.Name } }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("■ 이 사전을 만들 때 쓴 모드 ($($Off.Count + $Tr.Count + $Mods.Count)개, $(Get-Date -Format 'yyyy-MM-dd HH:mm') 기준)`r`n")
    if ($Off.Count -gt 0) { [void]$sb.Append('  공식: ' + (@($Off | ForEach-Object { & $nv $_ }) -join ', ') + "`r`n") }
    if ($Tr.Count -gt 0) { [void]$sb.Append('  번역 모드: ' + (@($Tr | ForEach-Object { & $nv $_ }) -join ', ') + "`r`n") }
    if ($Mods.Count -gt 0) {
        [void]$sb.Append("  모드:`r`n")
        $lines = @($Mods | ForEach-Object {
            $t = if ($_.Title) { $_.Title.Trim() } else { $_.Name }
            "    $t (" + (& $nv $_) + ')'
        } | Sort-Object)
        foreach ($l in $lines) { [void]$sb.Append($l).Append("`r`n") }
    }
    if (-not (Test-Path -LiteralPath $DictData)) { New-Item -ItemType Directory -Path $DictData -Force | Out-Null }
    Write-TextUtf8 (Join-Path $DictData '사용한 모드.txt') $sb.ToString()
}

function Main {
    Update-Shortcut '사전만들기' $DictIcon
    Write-Host "=== 한글화 번역 사전 $ToolVersion - 사전 만들기 ===" -ForegroundColor Cyan
    $paths = Resolve-Paths $env:LOC_ARG
    $modsDir = $paths[0]; $dataDir = $paths[1]
    Write-Host "mods 폴더: $modsDir"
    if ($dataDir) { Write-Host "팩토리오 data 폴더: $dataDir" }
    else {
        Write-Host '[경고] 팩토리오 설치 폴더(data)를 찾지 못해 공식 번역 없이 만듭니다.' -ForegroundColor Yellow
        Write-Host '       팩토리오 설치 폴더를 이 파일 위에 끌어다 놓으면 공식 번역도 넣을 수 있습니다.' -ForegroundColor Yellow
    }

    if (-not (Test-Path -LiteralPath $DictDir)) { New-Item -ItemType Directory -Path $DictDir | Out-Null }
    Move-DictData
    $manual = Load-Manual (Join-Path $DictDir 'glossary_manual.json')
    $script:CurManual = $manual
    Init-DictHistory

    # 다른 사람에게 받은 사전: 내 번역과 다를 때 어느 쪽을 쓸지 물음
    $script:RecvFirst = $false
    $recv = Load-Received (Join-Path $ToolDir '받은 사전')
    if ($recv.Count -gt 0) {
        Write-Host '내 번역과 다를 때 어느 쪽을 쓸까요?'
        Write-Host '  1 내 번역 우선 (Enter)'
        Write-Host '  2 받은 사전 우선 (내 확정 번역만 받은 사전보다 앞)'
        while ($true) {
            $a = ([string](Read-Host '번호를 고르세요')).Trim()
            if ($a -eq '' -or $a -eq '1') { break }
            if ($a -eq '2') {
                $script:RecvFirst = $true
                $Priority['recv-manual'] = 4.8; $Priority['recv'] = 4.6
                break
            }
            Write-Host '  1 또는 2를 입력하세요.' -ForegroundColor Yellow
        }
        Write-Host $(if ($script:RecvFirst) { '받은 사전을 우선합니다.' } else { '내 번역을 우선합니다.' })
    }

    $modList = (Read-TextUtf8 (Join-Path $modsDir 'mod-list.json')) | ConvertFrom-Json
    $enabled = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($m in $modList.mods) { if ($m.enabled) { [void]$enabled.Add([string]$m.name) } }
    [void]$enabled.Add($SuppName)
    [void]$enabled.Add($PersonalName)
    [void]$enabled.Add('core')

    Write-Host '모드 파일 확인 중...'
    $all = Get-ModSources $modsDir
    # 모드 번역 도우미 설정이 "모든 모드"면 비활성화된 모드와 모든 공식 모드도 읽음
    $allMods = Test-HelperAllMods
    if ($allMods) {
        foreach ($n in @($all.Keys)) { [void]$enabled.Add($n) }
        foreach ($m in $OfficialMods) { [void]$enabled.Add($m) }
        Write-Host 'mods 폴더의 모든 모드를 읽습니다. (비활성화된 모드 포함, 모드 번역 도우미 설정을 따름)'
    } else {
        Write-Host '활성화된 모드만 읽습니다. (모드 번역 도우미 설정을 따름)'
    }
    # 한글화 보충과 개인용 번역은 같은 상위 폴더의 모드 번역 도우미 "작업 중인 모드"를 먼저 씀 (mods의 zip보다 최신)
    $parentDir = Split-Path -Parent $ToolDir
    if ($parentDir) {
        foreach ($sib in (Get-ChildItem -LiteralPath $parentDir -Directory -ErrorAction SilentlyContinue)) {
            foreach ($on in @($SuppName, $PersonalName)) {
                $wp = Join-Path (Join-Path $sib.FullName '작업 중인 모드') $on
                if (Test-Path -LiteralPath (Join-Path $wp 'info.json')) {
                    $wm = Read-DirMod $wp; if ($wm -ne $null) { $all[$on] = $wm }
                }
            }
        }
    }

    # 모드별 영어/한국어 (켜져 있는 모드만, 모든 모드 설정이면 전부)
    $modEn = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
    $modKo = @{}
    $kindOf = @{}
    $order = New-Object System.Collections.Generic.List[string]
    $sklFiles = @(); $supFiles = @(); $perFiles = @()
    $offMods = New-Object System.Collections.Generic.List[object]   # 사용한 모드 목록용
    $trMods = New-Object System.Collections.Generic.List[object]
    $usedMods = New-Object System.Collections.Generic.List[object]

    if ($dataDir) {
        foreach ($m in $OfficialMods) {
            $loc = Join-Path $dataDir "$m\locale"
            if (-not (Test-Path -LiteralPath $loc)) { continue }
            if (-not $enabled.Contains($m)) { continue }
            $mod = Read-DirMod (Join-Path $dataDir $m)
            if ($mod -eq $null) { $mod = [pscustomobject]@{ Name = $m; Version = ''; Title = ''; IsZip = $false; Path = (Join-Path $dataDir $m); Prefix = '' } }
            $offMods.Add($mod)
            $modEn[$m] = Merge-Locale (Get-LocaleFiles $mod 'en')
            $modKo[$m] = Merge-Locale (Get-LocaleFiles $mod 'ko')
            $kindOf[$m] = 'official'
            $order.Add($m)
        }
    }

    $names = [string[]]@($all.Keys | Where-Object { $enabled.Contains($_) })
    [Array]::Sort($names, $Ord)
    $i = 0
    foreach ($name in $names) {
        $i++
        Write-Host ("  ({0}/{1}) {2}" -f $i, $names.Count, $name)
        $mod = $all[$name]
        try {
            if ($name -eq $SklName) { $sklFiles = Get-LocaleFiles $mod 'ko'; $trMods.Add($mod); continue }
            if ($name -eq $SuppName) { $supFiles = Get-LocaleFiles $mod 'ko'; $trMods.Add($mod); continue }
            if ($name -eq $PersonalName) { $perFiles = Get-LocaleFiles $mod 'ko'; $trMods.Add($mod); continue }
            if ($modEn.ContainsKey($name)) { continue }
            $usedMods.Add($mod)
            $modEn[$name] = Merge-Locale (Get-LocaleFiles $mod 'en')
            $modKo[$name] = Merge-Locale (Get-LocaleFiles $mod 'ko')
            $kindOf[$name] = 'mod'
            $order.Add($name)
        } catch {
            Write-Host "    [경고] 번역 파일 읽기 실패: $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }

    Write-UsedMods $offMods $trMods $usedMods

    # 게임에 실제 적용되는 영어 (공식 위에 모드가 덮어씀): 대상 모드에 키가 없을 때 대신 사용
    $effEn = New-Dict
    foreach ($m in $order) { foreach ($kv in $modEn[$m].GetEnumerator()) { $effEn[$kv.Key] = $kv.Value } }

    # 모드 번역 도우미가 원문 변경으로 잡은 키 (영어가 바뀌었는데 번역은 옛날 것)는 사전에서 뺌
    $snapPath = Find-Snapshot
    if ($snapPath) { $snap = Load-Snapshot $snapPath }
    else {
        $snap = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
        Write-Host '[경고] 모드 번역 도우미의 원문 기록을 찾지 못해, 원문이 바뀐 번역도 빼지 않고 만듭니다.' -ForegroundColor Yellow
        Write-Host '       두 도구 폴더를 같은 상위 폴더 안에 두세요.' -ForegroundColor Yellow
    }
    $script:changedSkip = 0
    $script:changedList = New-Object System.Collections.Generic.List[string]

    # (영어, 한국어, 종류, 출처, 섹션) 모으기
    $pairs = New-Object System.Collections.Generic.List[object]
    function Add-Pairs([string]$Kind, [string]$Label, [string]$Target, $EnTable, $KoTable, $Fallback) {
        $old = $null
        if ($Target -and $snap.ContainsKey($Target)) { $old = $snap[$Target] }
        foreach ($kv in $KoTable.GetEnumerator()) {
            $ev = $null; $own = $false
            if ($EnTable.TryGetValue($kv.Key, [ref]$ev)) {
                # 대상 모드가 빈 값으로 둔 키는 짝지을 영어가 없으므로 뺌 (다른 모드의 영어로 대신하지 않음)
                if ([string]::IsNullOrWhiteSpace($ev)) { continue }
                $own = $true
            } else {
                # 대상 모드에 키가 아예 없을 때만 게임에 적용되는 영어로 대신함 (예: 조건부 번역)
                $ev = $null
                if ($Fallback -ne $null) { [void]$Fallback.TryGetValue($kv.Key, [ref]$ev) }
            }
            $ko = $kv.Value
            if (-not $ev -or -not $ko) { continue }
            $us = $kv.Key.IndexOf([char]0x1F)
            $sec = $kv.Key.Substring(0, $us)
            # 서식 없는 복사본(_nocolor) 키는 원래 키가 있으면 뺌 (원래 키를 서식만 지워서 씀)
            $name = $kv.Key.Substring($us + 1)
            if ($name.EndsWith('_nocolor')) {
                $orig = $sec + [char]0x1F + $name.Substring(0, $name.Length - '_nocolor'.Length)
                if ($EnTable.ContainsKey($orig) -or ($Fallback -ne $null -and $Fallback.ContainsKey($orig))) { continue }
            }
            if ($own -and $old -ne $null) {
                $prev = $null
                if ($old.TryGetValue($sec + '.' + $kv.Key.Substring($us + 1), [ref]$prev) -and $prev.Trim() -cne $ev) {
                    $script:changedSkip++
                    $script:changedList.Add(("[{0}] {1}.{2}`r`n  출처:        {3}`r`n  기록된 영어: {4}`r`n  지금 영어:   {5}`r`n  번역:        {6}" -f $Target, $sec, $kv.Key.Substring($us + 1), $Label, $prev.Trim(), $ev, $kv.Value))
                    continue
                }
            }
            if ($NewlineRe.IsMatch($ev) -or $NewlineRe.IsMatch($ko)) { continue }
            if ($RefRe.IsMatch($ev) -or $RefRe.IsMatch($ko)) { continue }
            $ev = Strip-Tags $ev; $ko = Strip-Tags $ko
            if (-not $ev -or -not $HangulRe.IsMatch($ko)) { continue }
            $pairs.Add([pscustomobject]@{ En = $ev; Ko = $ko; Kind = $Kind; Label = $Label; Section = $sec })
        }
    }

    foreach ($m in $order) {
        $t = if ($kindOf[$m] -eq 'official') { '' } else { $m }
        Add-Pairs $kindOf[$m] $m $t $modEn[$m] $modKo[$m] $null
    }
    foreach ($set in @(@($perFiles, 'personal', $PersonalName), @($supFiles, 'supplement', $SuppName), @($sklFiles, 'skl', $SklName))) {
        foreach ($f in $set[0]) {
            # 조건부 번역 (_conditional.cfg, 키: 모드:섹션:이름): 그 모드의 번역으로 넣음
            if ($f.File -eq '_conditional') {
                $byMod = @{}
                foreach ($raw in ($f.Text.TrimStart([char]0xFEFF) -split "`r?`n")) {
                    $line = $raw.Trim()
                    if ($line.Length -eq 0 -or $line[0] -eq ';' -or $line[0] -eq '[') { continue }
                    $eq = $line.IndexOf('='); if ($eq -lt 0) { continue }
                    $cp = $line.Substring(0, $eq).Split(':')
                    if ($cp.Count -lt 3 -or -not $Sections.Contains($cp[1])) { continue }
                    if (-not $byMod.ContainsKey($cp[0])) { $byMod[$cp[0]] = New-Dict }
                    $byMod[$cp[0]][$cp[1] + [char]0x1F + ($cp[2..($cp.Count - 1)] -join ':')] = $line.Substring($eq + 1).Trim()
                }
                foreach ($cm in $byMod.Keys) {
                    if (-not $modEn.ContainsKey($cm)) { continue }
                    Add-Pairs $set[1] $set[2] $cm $modEn[$cm] $byMod[$cm] $effEn
                }
                continue
            }
            $target = Get-ModFromFile $f.File $modEn
            if ($target -eq $null) { continue }          # 설치되지 않은 모드: 영어 원문을 알 수 없음
            $ko = New-Dict
            Parse-NameCfg $f.Text $ko
            Add-Pairs $set[1] $set[2] $target $modEn[$target] $ko $effEn
        }
    }
    # 원문이 바뀌어 뺀 번역 목록
    $chPath = Join-Path $DictDir '원문변경으로뺀번역.txt'
    $chText = New-Object System.Text.StringBuilder
    [void]$chText.Append("원문이 바뀌어 사전에서 뺀 번역 ($(Get-Date -Format 'yyyy-MM-dd HH:mm'))`r`n")
    [void]$chText.Append("모드 번역 도우미의 원문 기록(.데이터\원문스냅샷.txt)에 적힌 영어와 지금 모드의 영어가 다른 번역입니다.`r`n")
    if ($script:changedList.Count -eq 0) { [void]$chText.Append("`r`n없음`r`n") }
    foreach ($x in $script:changedList) { [void]$chText.Append("`r`n").Append($x).Append("`r`n") }
    if (-not (Test-Path -LiteralPath $DictDir)) { New-Item -ItemType Directory -Path $DictDir -Force | Out-Null }
    Write-TextUtf8 $chPath $chText.ToString()
    if ($script:changedSkip -gt 0) {
        Write-Host "원문이 바뀐 번역 $($script:changedSkip)개는 빼고 만듭니다. (목록: $chPath)"
        $shown = 0
        foreach ($x in $script:changedList) {
            if ($shown -ge 3) { break }
            Write-Host ('  ' + ($x -replace "`r`n", "`r`n  ")) -ForegroundColor DarkGray
            $shown++
        }
    }
    foreach ($rp in $recv) { $pairs.Add($rp) }
    $manualPath = Join-Path $DictDir 'glossary_manual.json'
    $res = Build-Result $pairs $manual
    Write-Outputs $res
    $open = @($res.Terms | Where-Object { $_.Conflict -and -not $_.Confirmed })
    Write-Host ''
    Write-Host "완료: 용어 $($res.Terms.Count)개 / 충돌 $($res.ConflictCount)개 (미확정 $($open.Count)개)" -ForegroundColor Green
    Write-Host "결과 폴더: $DictDir"
    if ($open.Count -eq 0) { return }

    Write-Host ''
    $ans = [string](Read-Host "미확정 충돌 $($open.Count)개를 지금 확정할까요? (Y/N, Enter: Y)")
    if ($ans.Trim() -ne '' -and $ans.Trim() -notmatch '^(y|yes|ㅛ)$') {
        Write-Host '확정하지 않았습니다. 미확정 항목은 충돌목록.txt에서 볼 수 있습니다.'
        return
    }
    $changed = Confirm-Conflicts $open $manual $manualPath
    if ($changed -gt 0) {
        Write-Host ''
        Write-Host "확정한 ${changed}개를 반영해 사전을 다시 만듭니다..."
        $res = Build-Result $pairs $manual
        Write-Outputs $res
        $open = @($res.Terms | Where-Object { $_.Conflict -and -not $_.Confirmed })
        Write-Host "완료: 용어 $($res.Terms.Count)개 / 충돌 $($res.ConflictCount)개 (미확정 $($open.Count)개)" -ForegroundColor Green
    }
}

try { Main } catch {
    Write-Host ''
    Write-Host "[오류] $($_.Exception.Message)" -ForegroundColor Red
}
