$ErrorActionPreference = 'Stop'
try {
    $root = Join-Path $env:LOCALAPPDATA 'ClassCampaignPPT'
    $appSource = Join-Path $PSScriptRoot 'app'
    $appTarget = Join-Path $root 'app'
    $required = @('index.html','style.css','app.js','template-data.js','app.ico')
    foreach ($file in $required) {
        if (-not (Test-Path -LiteralPath (Join-Path $appSource $file) -PathType Leaf)) {
            throw "缺少安装文件：$file。请先完整解压 ZIP 再运行 Install.cmd。"
        }
    }
    New-Item -Path $root -ItemType Directory -Force | Out-Null
    New-Item -Path $appTarget -ItemType Directory -Force | Out-Null
    foreach ($file in $required) {
        Copy-Item -LiteralPath (Join-Path $appSource $file) -Destination (Join-Path $appTarget $file) -Force
    }
    foreach ($file in @('Uninstall.ps1','Uninstall.cmd','README.md')) {
        $src = Join-Path $PSScriptRoot $file
        $dst = Join-Path $root $file
        if ((Test-Path -LiteralPath $src) -and ($src -ne $dst)) {
            Copy-Item -LiteralPath $src -Destination $dst -Force
        }
    }

    $index = Join-Path $appTarget 'index.html'
    $fileUri = ([System.Uri]::new($index)).AbsoluteUri
    $browser = $null
    $locations = @()
    $pf86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')
    if ($pf86) {
        $locations += (Join-Path $pf86 'Microsoft\Edge\Application\msedge.exe')
        $locations += (Join-Path $pf86 'Google\Chrome\Application\chrome.exe')
    }
    if ($env:ProgramFiles) {
        $locations += (Join-Path $env:ProgramFiles 'Microsoft\Edge\Application\msedge.exe')
        $locations += (Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe')
    }
    $locations += (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\Application\msedge.exe')
    $locations += (Join-Path $env:LOCALAPPDATA 'Google\Chrome\Application\chrome.exe')
    foreach($candidate in $locations) {
        if(Test-Path -LiteralPath $candidate -PathType Leaf) { $browser=$candidate; break }
    }
    $desktop = [Environment]::GetFolderPath([Environment+SpecialFolder]::DesktopDirectory)
    if ([string]::IsNullOrWhiteSpace($desktop) -or -not (Test-Path -LiteralPath $desktop -PathType Container)) {
        throw 'Windows 桌面目录不可用，请确认存在可写入的个人桌面。'
    }
    $shortcutPath = Join-Path $desktop '红金竞选PPT.lnk'
    $shell = New-Object -ComObject WScript.Shell
    $shortcut = $shell.CreateShortcut($shortcutPath)
    if ($browser) {
        $shortcut.TargetPath = $browser
        $shortcut.Arguments = '--app="' + $fileUri + '"'
    } else {
        $shortcut.TargetPath = $index
        $shortcut.Arguments = ''
    }
    $shortcut.WorkingDirectory = $appTarget
    $shortcut.IconLocation = (Join-Path $appTarget 'app.ico') + ',0'
    $shortcut.Description = '红金竞选 PPT 制作工具（本地运行）'
    $shortcut.Save()
    if (-not (Test-Path -LiteralPath $shortcutPath -PathType Leaf)) { throw '桌面快捷方式创建失败。' }

    Write-Host '安装成功。桌面已创建“红金竞选PPT”快捷方式。' -ForegroundColor Green
    Write-Host "安装目录: $root"
    if ($browser) {
        Start-Process -FilePath $browser -ArgumentList ('--app="' + $fileUri + '"')
    } else {
        Start-Process -FilePath $index
    }
    exit 0
} catch {
    Write-Host ('安装失败：' + $_.Exception.Message) -ForegroundColor Red
    exit 1
}
