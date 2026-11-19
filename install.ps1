# PO 작업실 설치 · 업데이트. 다시 실행하면 프로그램만 새것으로 바꾸고 데이터 폴더는 그대로 둔다.
# 쓰는 법(Windows PowerShell):
#   [Net.ServicePointManager]::SecurityProtocol='Tls12'; & ([scriptblock]::Create((irm https://raw.githubusercontent.com/dgkim3333-hash/po-workroom/main/install.ps1)))
# 데이터 폴더를 바꾸려면 끝에 -Data 'D:\PO작업실' 처럼 붙인다.
# 업데이트(이미 설치된 PC): 같은 한 줄. 자료 폴더 · 표 · 기록 · 결과 파일은 그대로 두고, 키를 다시 묻지 않고, PC 준비를 다시 하지 않는다.
param(
    [string]$Data = 'C:\PO작업실',
    [string]$Target = 'C:\dev\po-workroom',
    [string]$RepoZip = 'https://github.com/dgkim3333-hash/po-workroom/archive/refs/heads/main.zip'
)
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = 'Tls12'

function Stop-Install($message) {
    Write-Host ''
    Write-Host $message -ForegroundColor Red
    throw $message
}

function Get-ProgramPrint($folder) {
    # 「프로그램 지문」(about 첫 줄). 못 구하면 빈 글자. 부품(.venv)이 없으면 만들지 않고 건너뛴다
    $python = Join-Path $folder '.venv\Scripts\python.exe'
    if (-not (Test-Path -LiteralPath $python) -or -not (Test-Path -LiteralPath (Join-Path $folder 'workroom'))) { return '' }
    $ErrorActionPreference = 'Continue'   # 안내 글(stderr)이 오류로 바뀌어 중간에 끊기지 않게
    # Windows PowerShell 5.1 은 프로그램 출력을 콘솔 코드 페이지(949)로 읽어 파이썬의 UTF-8 한글이 깨진다(검증2 I1). 잠깐 UTF-8 로 읽고 되돌린다
    $oldEncoding = $null
    try { $oldEncoding = [Console]::OutputEncoding; [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false } catch { }
    Push-Location -LiteralPath $folder
    try {
        $line = & $python -m workroom about 2>&1 | ForEach-Object { "$_" } | Where-Object { $_ -like '프로그램 지문:*' } | Select-Object -First 1
        if ($line) { return ($line -replace '^프로그램 지문:\s*', '') }
        return ''
    } catch { return '' } finally {
        Pop-Location
        if ($oldEncoding) { try { [Console]::OutputEncoding = $oldEncoding } catch { } }
    }
}

# 0. 처음 설치인지 업데이트인지: 프로그램 폴더에 작업실위치.txt 가 있으면 업데이트
$locationFile = Join-Path $Target '작업실위치.txt'
$isUpdate = Test-Path -LiteralPath $locationFile
if ($isUpdate -and -not $PSBoundParameters.ContainsKey('Data')) {
    # 업데이트 때는 지금 쓰는 자료 폴더를 그대로 쓴다(-Data 를 주지 않았으면)
    $saved = (Get-Content -LiteralPath $locationFile -Encoding UTF8 -TotalCount 1).Trim()
    if ($saved) { $Data = $saved }
}
if ($isUpdate) { Write-Host 'PO 작업실 업데이트를 시작합니다. 자료 폴더는 그대로 둡니다.' } else { Write-Host 'PO 작업실 설치를 시작합니다.' }

# 1. uv 확인(파이썬 실행 도구). 없으면 기본 설치를 먼저 해야 한다
if (-not (Get-Command uv -ErrorAction SilentlyContinue)) {
    Stop-Install 'uv 가 없습니다. 먼저 uv 를 설치하고 PowerShell 을 새로 연 뒤 다시 실행하세요.'
}
foreach ($path in @($Target, $Data)) {
    if ($path -match 'OneDrive') { Stop-Install "OneDrive 폴더는 쓸 수 없습니다: $path" }
    if ($path.StartsWith('\\')) { Stop-Install "네트워크 폴더는 쓸 수 없습니다: $path" }
}
$before = if ($isUpdate) { Get-ProgramPrint $Target } else { '' }

# 2. 프로그램 받기(GitHub zip). 보존: .venv, 작업실위치.txt, .claude\settings.local.json(데이터 폴더 허용)
#    자료 폴더($Data)는 여기서 건드리지 않는다
$zip = Join-Path $env:TEMP 'po-workroom-main.zip'
$unpack = Join-Path $env:TEMP ('po-workroom-' + [guid]::NewGuid().ToString('N'))
Write-Host '프로그램을 받는 중입니다...'
Invoke-WebRequest -Uri $RepoZip -OutFile $zip -UseBasicParsing
Expand-Archive -LiteralPath $zip -DestinationPath $unpack -Force
$fresh = Get-ChildItem -LiteralPath $unpack -Directory | Select-Object -First 1
if (-not $fresh) { Stop-Install '받은 파일이 비어 있습니다. 인터넷 연결을 확인하세요.' }
New-Item -ItemType Directory -Force -Path $Target | Out-Null
foreach ($old in @('workroom', 'tests', 'pc-setup', (Join-Path '.claude' 'skills'), (Join-Path '.claude' 'hooks'))) {
    $oldPath = Join-Path $Target $old
    if (Test-Path -LiteralPath $oldPath) { Remove-Item -LiteralPath $oldPath -Recurse -Force }
}
Get-ChildItem -LiteralPath $fresh.FullName -Force | Copy-Item -Destination $Target -Recurse -Force
Remove-Item -LiteralPath $zip, $unpack -Recurse -Force -ErrorAction SilentlyContinue

# 3. 파이썬 패키지 준비
Push-Location -LiteralPath $Target
try {
    Write-Host '필요한 부품을 준비하는 중입니다(처음은 1~3분)...'
    & uv sync
    if ($LASTEXITCODE -ne 0) { Stop-Install 'uv sync 가 실패했습니다. 위의 빨간 글자를 대표에게 보내 주세요.' }

    # 4. 데이터 폴더 준비(이미 있으면 기존 자료는 그대로 · 새 판에서 생긴 폴더만 더함)
    & uv run python -m workroom init --data $Data
    if ($LASTEXITCODE -ne 0) { Stop-Install '데이터 폴더를 준비하지 못했습니다. 위의 글자를 대표에게 보내 주세요.' }

    # 5. PC 준비는 처음 설치 때만(Claude 설정 파일에 기본 MCP 서버, 전역 지침, 붙여 넣을 Claude 지침). 실패해도 설치는 끝난 것으로 본다
    if (-not $isUpdate) {
        Write-Host ''
        & uv run python -m workroom pc-setup
        if ($LASTEXITCODE -ne 0) { Write-Host 'PC 준비를 끝내지 못했습니다. 위의 글자를 대표에게 보내 주세요. PO 작업실 설치는 끝났습니다.' -ForegroundColor Yellow }
    }
}
finally {
    Pop-Location
}

# 6. 바탕화면에 「PO 작업실 프롬프트」 바로가기(메모장으로 프롬프트_모음.txt 를 엶). 업데이트 때도 다시 만든다. 실패해도 설치는 끝난 것으로 본다
try {
    $desktop = [Environment]::GetFolderPath('Desktop')
    $link = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $desktop 'PO 작업실 프롬프트.lnk'))
    $link.TargetPath = Join-Path $env:WINDIR 'notepad.exe'
    $link.Arguments = '"' + (Join-Path $Target '프롬프트_모음.txt') + '"'
    $link.Description = 'PO 작업실에서 붙여 넣는 프롬프트 모음'
    $link.Save()
    Write-Host "바탕화면에 「PO 작업실 프롬프트」 바로가기를 두었습니다(메모장으로 열림)."
}
catch {
    Write-Host "바탕화면 바로가기를 만들지 못했습니다. $Target\프롬프트_모음.txt 를 메모장으로 여세요." -ForegroundColor Yellow
}

Write-Host ''
if ($isUpdate) {
    $after = Get-ProgramPrint $Target
    Write-Host '업데이트가 끝났습니다.' -ForegroundColor Green
    if ($before -and $after) { Write-Host "  프로그램: $before → $after" } elseif ($after) { Write-Host "  프로그램: $after" }
    Write-Host "  자료 폴더 $Data 의 표 · 기록 · 결과 파일은 그대로입니다. 마크업표 · 고객표 · 양식을 다시 넣지 않아도 됩니다."
    Write-Host '  Code 에서 쓰던 대로 하면 됩니다(열려 있던 Code 창은 새로 열면 새 판이 확실히 쓰입니다).'
    Write-Host "  PC 준비(MCP 서버 · 키)를 다시 하려면: cd $Target 다음 uv run python -m workroom pc-setup"
    return
}
Write-Host '설치가 끝났습니다.' -ForegroundColor Green
Write-Host '이제 할 일(자세한 것은 안내서):'
Write-Host "  안내서: $Target\pc-setup\PC준비_안내.md"
Write-Host '  1. Claude 앱을 켜고 「설정 → 계정 → 프로필」의 「Claude 지침」 칸에 Ctrl+V 로 붙여 넣고 저장합니다.'
Write-Host "  2. $Data\마크업표.xlsx 를 회사 마크업표로 바꾸고, 회사 CI · DN 양식을 $Data\CIDN양식.xlsx 로 넣습니다."
Write-Host "  3. Code 탭에서 폴더 $Target 을 엽니다."
Write-Host '  4. 「PO 정리해 줘」라고 말하면 됩니다. 허용 창이 뜨면 「항상 허용」(안내서 8번).'
