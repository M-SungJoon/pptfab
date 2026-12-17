# 피티팹(PPT-Fab) 설치 - 키트를 PC에 한 벌 두고 AI 앱(Claude Code · Codex · Antigravity/Gemini)에 연결합니다.
#   INSTALL.cmd     GitHub 최신 릴리스를 %LOCALAPPDATA%\pptfab 에 설치 (인터넷이 없으면 이 폴더의 키트로)
#   UPDATE.cmd      업데이트 (INSTALL.cmd와 같음)
#   UNINSTALL.cmd   제거 (글꼴 · Python 패키지는 남깁니다)
# 앱 연결: Claude Code ~/.claude/skills/<이름> · Codex ~/.codex/skills/<이름> (폴더 연결, 관리자 권한 불필요)
#          Codex ~/.codex/AGENTS.md · Antigravity/Gemini ~/.gemini/GEMINI.md 에 안내 문단 (표시된 구간만 바꿈)
# -Name · -Label · -Description · -When · -Call: 키트를 다른 이름으로 한 벌 더 둘 때 (폴더 · 스킬 · 안내 문단이 따로 생김).
#   -When의 {kit}은 그 앱이 읽을 지침 파일 경로로 바뀝니다.
# 주의: Claude 앱 안에서 실행하면 AppData가 앱 전용 공간으로 바뀌어 다른 앱이 키트를 못 봅니다. 직접 더블클릭하세요.
param(
    [switch]$Uninstall, [switch]$Local, [switch]$NoSetup, [switch]$NoPause,
    [string]$Name = "pptfab", [string]$Label = "", [string]$Description = "", [string]$When = "", [string]$Call = "피티팹으로 …",
    [string]$HomeDir = $env:USERPROFILE,
    [string]$Root = $env:LOCALAPPDATA,
    [string]$ZipUrl = "https://github.com/M-SungJoon/pptfab/releases/latest/download/pptfab-skill.zip"
)
$ErrorActionPreference = "Stop"
$Here = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path))   # kit root
if ($Name -notmatch '^pptfab(-[a-z0-9]+)?$') { Write-Host "이름은 pptfab 또는 pptfab-<영소문자·숫자> 형식이어야 합니다: $Name" -ForegroundColor Yellow; exit 1 }
$Suffix = if ($Label) { " ($Label)" } else { "" }
$Kit = Join-Path $Root $Name
function Say($t, $c = "Gray") { Write-Host $t -ForegroundColor $c }
function Done { if (-not $NoPause) { Read-Host "`nEnter를 누르면 닫힙니다" | Out-Null } }
$Utf8 = New-Object System.Text.UTF8Encoding($false)

function Is-Link($p) { if (-not (Test-Path -LiteralPath $p)) { return $false }; return [bool]((Get-Item -LiteralPath $p -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) }
function Remove-Link($p) { if (Is-Link $p) { cmd /c rmdir "`"$p`"" | Out-Null } }   # removes the link only, never the target
function Set-Link($link, $target) {
    if (Is-Link $link) { Remove-Link $link }
    elseif (Test-Path -LiteralPath $link) { Say "  건너뜀  $link 에 연결이 아닌 실제 폴더가 있습니다. 직접 지운 뒤 다시 실행하세요." "Yellow"; return $false }
    New-Item -ItemType Directory -Force (Split-Path -Parent $link) | Out-Null
    New-Item -ItemType Junction -Path $link -Target $target | Out-Null
    return $true
}
function Set-Block($file, $text) {
    # replace (or with $text = $null, remove) the <!-- name:begin --> ... <!-- name:end --> block, keep everything else
    $old = if (Test-Path -LiteralPath $file) { [IO.File]::ReadAllText($file) } else { "" }
    $pat = "(?s)(\r?\n)*<!-- " + [regex]::Escape($Name) + ":begin.*?<!-- " + [regex]::Escape($Name) + ":end -->(\r?\n)?"
    $new = [regex]::Replace($old, $pat, "`r`n`r`n")
    if ($new -ne $old) { $new = [regex]::Replace($new, "(\r?\n){3,}", "`r`n`r`n").TrimStart() }
    $new = $new.TrimEnd()
    if ($text) { $new = $new + $(if ($new) { "`r`n`r`n" } else { "" }) + $text }
    if ($new) { $new += "`r`n" }
    if ($new -eq $old) { return }
    if ($old -and -not (Test-Path -LiteralPath "$file.pptfab.bak")) { Copy-Item -LiteralPath $file "$file.pptfab.bak" }
    New-Item -ItemType Directory -Force (Split-Path -Parent $file) | Out-Null
    [IO.File]::WriteAllText($file, $new, $Utf8)
}
function Block($guide) {
    $kitPath = Join-Path $Kit $guide
    if ($When) { $w = $When.Replace("{kit}", "``$kitPath``") }
    else { $w = "피티팹 · PPT-Fab · Field Deck으로 발표자료(PPT · PPTX · 덱 · 슬라이드)를 만들어 달라는 요청이면 ``$kitPath``를 먼저 읽고 그대로 따른다." }
    return "<!-- ${Name}:begin (INSTALL.cmd가 관리하는 구간입니다. 직접 고치지 마세요) -->`r`n## 피티팹 PPT-Fab$Suffix`r`n$w 지침의 ``project/…`` 경로는 ``$Kit`` 기준이다. 키트 폴더는 고치지 않고, 결과물은 현재 작업 폴더나 사용자가 정한 폴더에 둔다.`r`n<!-- ${Name}:end -->"
}

$claude = Join-Path $HomeDir ".claude"; $codex = Join-Path $HomeDir ".codex"; $gemini = Join-Path $HomeDir ".gemini"
Say "`n=== 피티팹(PPT-Fab)$Suffix $(if ($Uninstall) { '제거' } else { '설치' }) ===`n" "Cyan"

# ---------------------------------------------------------------------------------------- uninstall
if ($Uninstall) {
    Remove-Link (Join-Path $claude "skills\$Name"); Remove-Link (Join-Path $codex "skills\$Name")
    Set-Block (Join-Path $codex "AGENTS.md") $null; Set-Block (Join-Path $gemini "GEMINI.md") $null
    Say "  OK  앱 연결 · 안내 문단을 지웠습니다. 창을 닫으면 $Kit 도 지웁니다. 글꼴과 Python 패키지는 남겨 둡니다." "Green"
    Done
    # UNINSTALL.cmd runs from inside the kit: delete the folder a moment after this window has closed
    if ((Split-Path -Leaf $Kit) -eq $Name -and (Test-Path -LiteralPath $Kit)) {
        Start-Process cmd.exe -ArgumentList "/c ping -n 3 127.0.0.1 >nul & rmdir /s /q `"$Kit`"" -WindowStyle Hidden
    }
    exit 0
}

# ---------------------------------------------------------------------------------------- 1. kit
Say "[1/3] 키트 → $Kit" "Cyan"
$src = $Here; $tmp = $null
if (-not $Local) {
    try {
        $tmp = Join-Path ([IO.Path]::GetTempPath()) ("pptfab-" + [guid]::NewGuid().ToString("N").Substring(0, 8))
        New-Item -ItemType Directory $tmp | Out-Null
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $ProgressPreference = "SilentlyContinue"
        Invoke-WebRequest -UseBasicParsing -Uri $ZipUrl -OutFile (Join-Path $tmp "kit.zip")
        Expand-Archive -LiteralPath (Join-Path $tmp "kit.zip") -DestinationPath $tmp
        $src = Join-Path $tmp "pptfab"
        if (-not (Test-Path (Join-Path $src "SKILL.md"))) { throw "zip에 pptfab/SKILL.md가 없습니다" }
        Say "  GitHub 최신 릴리스를 받았습니다."
    } catch {
        Say "  최신 릴리스를 받지 못했습니다($($_.Exception.Message)). 이 폴더의 키트로 설치합니다." "Yellow"
        $src = $Here
    }
}
if (-not (Test-Path (Join-Path $src "SKILL.md"))) { Say "  $src 에 SKILL.md가 없습니다. 키트 폴더 안의 INSTALL.cmd를 실행하세요." "Yellow"; Done; exit 1 }
$same = (Resolve-Path $src).Path.TrimEnd('\') -eq [IO.Path]::GetFullPath($Kit).TrimEnd('\')
if (-not $same) {
    New-Item -ItemType Directory -Force $Kit | Out-Null
    robocopy $src $Kit /MIR /R:1 /W:1 /NFL /NDL /NJH /NJS /NP | Out-Null
    if ($LASTEXITCODE -ge 8) { Say "  복사에 실패했습니다(robocopy $LASTEXITCODE). 키트 파일을 연 프로그램을 닫고 다시 실행하세요." "Yellow"; Done; exit 1 }
}
if ($tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
if ($Name -ne "pptfab") {
    # another copy is its own skill: its own name, and (with -Description) its own trigger
    $sk = Join-Path $Kit "SKILL.md"; $s = [IO.File]::ReadAllText($sk)
    $s = [regex]::Replace($s, "(?m)^name: .*$", "name: $Name", 1)
    if ($Description) { $s = [regex]::Replace($s, "(?m)^description: .*$", "description: $Description", 1) }
    if ($Label) { $s = [regex]::Replace($s, "(?m)^# 피티팹 PPT-Fab\s*$", "# 피티팹 PPT-Fab$Suffix", 1) }
    [IO.File]::WriteAllText($sk, $s, $Utf8)
}
$ver = if (Test-Path (Join-Path $Kit "VERSION")) { (Get-Content (Join-Path $Kit "VERSION") -Raw).Trim() } else { "?" }
Say "  OK  버전 $ver" "Green"

# ---------------------------------------------------------------------------------------- 2. setup
Say "`n[2/3] Python 패키지 · 글꼴 (SETUP)" "Cyan"
if ($NoSetup) { Say "  건너뜀 (-NoSetup)" }
else { & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $Kit "project\tools\fd_setup.ps1") -NoPause }

# ---------------------------------------------------------------------------------------- 3. apps
Say "`n[3/3] AI 앱 연결" "Cyan"
$none = $true
if (Test-Path $claude) {
    $none = $false
    if (Set-Link (Join-Path $claude "skills\$Name") $Kit) { Say "  OK  Claude Code   스킬 $Name" "Green" }
    $ip = Join-Path $claude "plugins\installed_plugins.json"
    if ($Name -eq "pptfab" -and (Test-Path $ip) -and ((Get-Content $ip -Raw) -match '"pptfab@')) {
        Say "        pptfab 플러그인도 설치되어 있어 스킬이 두 번 잡힙니다. Claude Code에서 /plugin uninstall pptfab@pptfab 로 지우세요." "Yellow"
    }
} else { Say "  --  Claude Code   설치되지 않음 (설치 후 다시 실행하면 연결됩니다)" }
if (Test-Path $codex) {
    $none = $false
    $ok = Set-Link (Join-Path $codex "skills\$Name") $Kit
    Set-Block (Join-Path $codex "AGENTS.md") (Block "AGENTS.md")
    Say "  OK  Codex         스킬 $Name + ~/.codex/AGENTS.md 안내" "Green"
} else { Say "  --  Codex         설치되지 않음" }
if (Test-Path $gemini) {
    $none = $false
    Set-Block (Join-Path $gemini "GEMINI.md") (Block "GEMINI.md")
    Say "  OK  Antigravity · Gemini   ~/.gemini/GEMINI.md 안내" "Green"
} else { Say "  --  Antigravity · Gemini   설치되지 않음" }
if ($none) { Say "  연결할 AI 앱을 찾지 못했습니다. 앱을 설치하고 한 번 실행한 뒤 이 파일을 다시 실행하세요." "Yellow" }

Say "`n설치를 마쳤습니다. 열려 있던 AI 앱은 새 세션(또는 다시 시작)부터 반영됩니다. 쓰는 법: `"$Call PPT 만들어 줘`"" "Cyan"
Done
