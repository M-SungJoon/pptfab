# 피티팹(PPT-Fab) 설치 도우미 - 키트 폴더의 SETUP.cmd를 더블클릭하면 실행됩니다 (브랜드북 §11).
# 하는 일: ① Python 확인(없으면 자동 설치 - winget, 안 되면 python.org 설치 파일) ② 패키지 설치
#          ③ 키트의 글꼴 중 없는 것만 현재 사용자에게 설치
#          ④ (선택) gpt-image 스킬 - Node.js가 없으면 nodejs.org 공식 zip을 사용자 폴더에 풀어 자동 설치(관리자 권한·Git 불필요),
#             스킬 저장소를 zip으로 내려받아 설치하고 ChatGPT 로그인을 시작 ⑤ fd_check_setup.py로 점검
# 관리자 권한이 필요 없습니다. 이미 있는 것은 건너뜁니다. 여러 번 실행해도 됩니다.
# 주의: Claude 앱 안에서 실행하면 글꼴·파일이 앱 전용 공간에 들어가 PowerPoint가 못 볼 수 있으니, 직접 더블클릭하세요.
param([switch]$GptImage, [switch]$NoGptImage, [switch]$NoPause, [string]$FontDir)

$ErrorActionPreference = "Stop"
$Tools = Split-Path -Parent $MyInvocation.MyCommand.Path
$Project = Split-Path -Parent $Tools
$Kit = Split-Path -Parent $Project
if (-not $FontDir) { $FontDir = Join-Path $Kit "fonts" }
function Say($t, $c = "Gray") { Write-Host $t -ForegroundColor $c }
function Ask($q) { $a = Read-Host "$q [Y/N]"; return ($a -match '^(y|yes|예|ㅛ)$') }
function Have($cmd) { return [bool](Get-Command $cmd -ErrorAction SilentlyContinue) }
function Refresh-Path { $env:Path = [Environment]::GetEnvironmentVariable("Path", "Machine") + ";" + [Environment]::GetEnvironmentVariable("Path", "User") }
function Add-UserPath($dir) {
    # put $dir on the user's PATH for good (no admin), and on this window's PATH right away
    $cur = [Environment]::GetEnvironmentVariable("Path", "User")
    $parts = @($cur -split ';' | Where-Object { $_ })
    if ($parts -notcontains $dir) { [Environment]::SetEnvironmentVariable("Path", (@($dir) + $parts) -join ';', "User") }
    Refresh-Path
    if (($env:Path -split ';') -notcontains $dir) { $env:Path = "$dir;$env:Path" }
}
function Download($url, $out) { Invoke-WebRequest -UseBasicParsing -Uri $url -OutFile $out }
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$ProgressPreference = "SilentlyContinue"   # Invoke-WebRequest is many times slower with the progress bar on PowerShell 5.1
$Arch = if ($env:PROCESSOR_ARCHITECTURE -eq "ARM64" -or $env:PROCESSOR_ARCHITEW6432 -eq "ARM64") { "arm64" } else { "x64" }
$haveWinget = Have "winget"

function Node-Major { if (-not (Have "node")) { return 0 }; try { return [int]((node --version) -replace '^v(\d+).*', '$1') } catch { return 0 } }
function Install-Node {
    # Node.js LTS (22 or newer) from nodejs.org as a zip, unpacked under %LOCALAPPDATA%\Programs - no admin, no installer window.
    # The download is checked against nodejs.org's SHASUMS256.txt before it is used.
    $tmp = Join-Path ([IO.Path]::GetTempPath()) ("pptfab-node-" + [guid]::NewGuid().ToString("N").Substring(0, 8))
    try {
        New-Item -ItemType Directory $tmp | Out-Null
        $idx = Invoke-RestMethod -UseBasicParsing "https://nodejs.org/dist/index.json"   # assign first: PS 5.1 pipes the array as one object
        $rel = $idx | Where-Object { $_.lts -and ([int]($_.version -replace '^v(\d+).*', '$1')) -ge 22 -and ($_.files -contains "win-$Arch-zip") } |
            Select-Object -First 1
        if (-not $rel) { throw "nodejs.org에서 설치할 버전을 찾지 못했습니다" }
        $v = $rel.version; $name = "node-$v-win-$Arch"
        Say "  Node.js $v 내려받는 중 (약 30MB)..."
        Download "https://nodejs.org/dist/$v/$name.zip" (Join-Path $tmp "node.zip")
        Download "https://nodejs.org/dist/$v/SHASUMS256.txt" (Join-Path $tmp "sums.txt")
        $want = (Select-String -Path (Join-Path $tmp "sums.txt") -Pattern ([regex]::Escape("$name.zip") + '$') | Select-Object -First 1).Line -replace '\s.*$', ''
        $got = (Get-FileHash (Join-Path $tmp "node.zip") -Algorithm SHA256).Hash
        if (-not $want -or $got -ne $want.ToUpper()) { throw "내려받은 파일의 검사값이 맞지 않습니다" }
        Expand-Archive -LiteralPath (Join-Path $tmp "node.zip") -DestinationPath $tmp
        $dst = Join-Path $env:LOCALAPPDATA "Programs\nodejs-pptfab"
        if (Test-Path $dst) { Remove-Item -LiteralPath $dst -Recurse -Force }
        New-Item -ItemType Directory -Force (Split-Path -Parent $dst) | Out-Null
        Move-Item -LiteralPath (Join-Path $tmp $name) $dst
        Add-UserPath $dst
        return $true
    } catch {
        Say "  Node.js 자동 설치(zip)에 실패했습니다: $($_.Exception.Message)" "Yellow"
        return $false
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

Say "`n=== 피티팹(PPT-Fab) 설치 도우미 ===`n" "Cyan"

# ① Python -----------------------------------------------------------------------------------------
Say "[1/5] Python" "Cyan"
$py = $null
foreach ($c in @("python", "py -3")) {
    try { $v = & ([scriptblock]::Create("$c -c `"import sys; print(sys.version_info >= (3, 9))`"")) 2>$null; if ($v -eq "True") { $py = $c; break } } catch {}
}
function Find-Py { foreach ($c in @("python", "py -3")) { try { $v = & ([scriptblock]::Create("$c -c `"print(1)`"")) 2>$null; if ($v -eq "1") { return $c } } catch {} }; return $null }
if (-not $py) {
    Say "  Python이 없어 자동으로 설치합니다(현재 사용자, 관리자 권한 불필요)..."
    if ($haveWinget) {
        try { winget install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements } catch {}
        Refresh-Path; $py = Find-Py
    }
    if (-not $py) {
        # no winget (or it failed): python.org's own installer, per-user and silent, adds python to PATH
        try {
            $exe = Join-Path ([IO.Path]::GetTempPath()) "python-3.12.10-setup.exe"
            $suffix = if ($Arch -eq "arm64") { "arm64" } else { "amd64" }
            Say "  python.org에서 Python 3.12 내려받는 중 (약 25MB)..."
            Download "https://www.python.org/ftp/python/3.12.10/python-3.12.10-$suffix.exe" $exe
            Start-Process $exe -ArgumentList "/quiet InstallAllUsers=0 PrependPath=1 Include_launcher=1 InstallLauncherAllUsers=0 Include_test=0" -Wait
            Remove-Item $exe -Force -ErrorAction SilentlyContinue
            Refresh-Path; $py = Find-Py
            if (-not $py) {   # PATH of this window may still miss it: use the known per-user location
                $p = Join-Path $env:LOCALAPPDATA "Programs\Python\Python312\python.exe"
                if (Test-Path $p) { $py = "& `"$p`"" }
            }
        } catch { Say "  Python 자동 설치에 실패했습니다: $($_.Exception.Message)" "Yellow" }
    }
    if (-not $py) { Say "  Python을 찾지 못했습니다. python.org에서 3.11 이상을 설치한 뒤(설치 화면에서 'Add python.exe to PATH' 체크) 이 창을 닫고 SETUP.cmd를 다시 실행하세요." "Yellow"; if (-not $NoPause) { Read-Host "Enter를 누르면 닫힙니다" }; exit 1 }
}
Say "  OK  $py" "Green"

# ② 패키지 -----------------------------------------------------------------------------------------
Say "`n[2/5] Python 패키지" "Cyan"
& ([scriptblock]::Create("$py -m pip install --user --disable-pip-version-check --no-warn-script-location -q -r `"$Tools\requirements.txt`""))
if ($LASTEXITCODE -ne 0) { Say "  pip 설치에 실패했습니다. 인터넷 연결을 확인하고 다시 실행하세요." "Yellow" } else { Say "  OK  python-pptx · lxml · pillow · numpy" "Green" }

# ③ 글꼴 --------------------------------------------------------------------------------------------
Say "`n[3/5] 글꼴 (Pretendard · Freesentation · 나눔고딕)" "Cyan"
$sysFonts = Join-Path $env:WINDIR "Fonts"
$userFonts = Join-Path $env:LOCALAPPDATA "Microsoft\Windows\Fonts"
$regKey = "HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Fonts"
if (-not (Test-Path $FontDir)) {
    Say "  키트에 fonts 폴더가 없습니다. 관리자에게 새 키트를 받거나 글꼴을 직접 설치하세요." "Yellow"
} else {
    Add-Type -Namespace FD -Name Gdi -MemberDefinition '[DllImport("gdi32.dll", CharSet = CharSet.Unicode)] public static extern int AddFontResource(string f);'
    New-Item -ItemType Directory -Force $userFonts | Out-Null
    if (-not (Test-Path $regKey)) { New-Item $regKey -Force | Out-Null }
    $added = 0; $skipped = 0
    foreach ($f in Get-ChildItem $FontDir -Recurse -File -Include *.ttf, *.otf) {
        if ((Test-Path (Join-Path $sysFonts $f.Name)) -or (Test-Path (Join-Path $userFonts $f.Name))) { $skipped++; continue }
        $dst = Join-Path $userFonts $f.Name
        Copy-Item $f.FullName $dst
        $kind = if ($f.Extension -ieq ".otf") { "OpenType" } else { "TrueType" }
        New-ItemProperty -Path $regKey -Name "$($f.BaseName) ($kind)" -Value $dst -PropertyType String -Force | Out-Null
        [void][FD.Gdi]::AddFontResource($dst)
        $added++
    }
    Say "  OK  새로 설치 ${added}개, 이미 있음 ${skipped}개" "Green"
    if ($added -gt 0) { Say "  열려 있던 PowerPoint는 다시 시작해야 새 글꼴이 보입니다." "Yellow" }
}

# ④ gpt-image (선택) ------------------------------------------------------------------------------
Say "`n[4/5] gpt-image 스킬 (선택 - 새 테마·본문 이미지를 만들 때만 필요, ChatGPT 유료 플랜 필요)" "Cyan"
$skill = Join-Path $env:USERPROFILE ".claude\skills\gpt-image\SKILL.md"
if (Test-Path $skill) {
    Say "  OK  이미 설치되어 있습니다." "Green"
} elseif ($NoGptImage -or -not ($GptImage -or (Ask "gpt-image 스킬을 설치할까요? (필요한 프로그램은 자동으로 설치되고, 마지막에 ChatGPT 로그인 창이 열립니다)"))) {
    Say "  건너뜀 - 나중에 SETUP.cmd를 다시 실행하면 설치할 수 있습니다."
} else {
    if ((Node-Major) -lt 22) {
        Say "  Node.js(스킬 실행에 필요한 프로그램)를 자동으로 설치합니다..."
        [void](Install-Node)
        if ((Node-Major) -lt 22 -and $haveWinget) {   # zip route failed (e.g. blocked download): try winget, which may show a Windows permission prompt
            try { winget install -e --id OpenJS.NodeJS.LTS --silent --accept-package-agreements --accept-source-agreements } catch {}
            Refresh-Path
        }
    }
    if ((Node-Major) -lt 22) {
        Say "  Node.js를 설치하지 못했습니다. 인터넷 연결을 확인하고 SETUP.cmd를 다시 실행하세요." "Yellow"
        Say "  (회사 PC에서 다운로드가 막혀 있다면 전산 담당자에게 'Node.js LTS 설치'를 요청하세요.)" "Yellow"
    } else {
        Say "  OK  Node.js $(node --version)" "Green"
        # the skill repository as a zip (no Git needed); refreshed on every run so a re-run also updates it
        $repo = Join-Path $env:USERPROFILE "gpt-image-skill"
        $mjs = Join-Path $repo "gpt-image\scripts\gpt_image.mjs"
        $tmp = Join-Path ([IO.Path]::GetTempPath()) ("pptfab-gi-" + [guid]::NewGuid().ToString("N").Substring(0, 8))
        try {
            New-Item -ItemType Directory $tmp | Out-Null
            Download "https://codeload.github.com/GENEXIS-AI/gpt-image-skill/zip/refs/heads/main" (Join-Path $tmp "gi.zip")
            Expand-Archive -LiteralPath (Join-Path $tmp "gi.zip") -DestinationPath $tmp
            $src = Get-ChildItem $tmp -Directory | Where-Object { Test-Path (Join-Path $_.FullName "gpt-image\scripts\gpt_image.mjs") } | Select-Object -First 1
            if (-not $src) { throw "zip에 gpt-image 스킬이 없습니다" }
            if (-not (Test-Path $repo)) { New-Item -ItemType Directory $repo | Out-Null }
            robocopy $src.FullName $repo /E /R:1 /W:1 /NFL /NDL /NJH /NJS /NP /XD .git generated-images | Out-Null
        } catch {
            Say "  스킬 파일을 내려받지 못했습니다: $($_.Exception.Message)" "Yellow"
        } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
        if (Test-Path $mjs) {
            # the skill's own installer: links the skill for Claude Code/Codex, installs Codex CLI from OpenAI's installer,
            # then starts "Sign in with ChatGPT" in the browser - the user signs in there; nothing here sees the account
            node $mjs bootstrap --target all --yes
            if (Test-Path $skill) { Say "  OK  gpt-image 스킬 설치 완료. Claude Code를 다시 시작하면 보입니다." "Green" }
            else { Say "  설치 결과를 확인하지 못했습니다. 위 메시지를 확인하세요." "Yellow" }
        } else { Say "  인터넷 연결을 확인하고 SETUP.cmd를 다시 실행하세요." "Yellow" }
    }
}

# ⑤ 점검 --------------------------------------------------------------------------------------------
Say "`n[5/5] 점검 (fd_check_setup.py)`n" "Cyan"
& ([scriptblock]::Create("$py `"$Tools\fd_check_setup.py`""))
Say ""
if (-not $NoPause) { Read-Host "Enter를 누르면 닫힙니다" }
