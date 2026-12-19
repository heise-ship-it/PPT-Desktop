$ErrorActionPreference = 'Stop'
try {
    $root = Join-Path $env:LOCALAPPDATA 'ClassCampaignPPT'
    $answer = Read-Host '确认移除红金竞选 PPT 工具（保留已导出的 PPTX）？输入 Y 确认'
    if ($answer -notmatch '^[yY]$') { Write-Host '已取消。'; exit 0 }
    $desktop = [Environment]::GetFolderPath([Environment+SpecialFolder]::DesktopDirectory)
    $shortcut = Join-Path $desktop '红金竞选PPT.lnk'
    if (Test-Path -LiteralPath $shortcut) { Remove-Item -LiteralPath $shortcut -Force }
    $app = Join-Path $root 'app'
    foreach ($file in @('index.html','style.css','app.js','template-data.js','app.ico')) {
        $p = Join-Path $app $file
        if (Test-Path -LiteralPath $p -PathType Leaf) { Remove-Item -LiteralPath $p -Force }
    }
    if ((Test-Path -LiteralPath $app) -and -not (Get-ChildItem -LiteralPath $app -Force | Select-Object -First 1)) {
        Remove-Item -LiteralPath $app -Force
    }
    Write-Host '已移除桌面快捷方式和应用文件。下载目录中的 PPTX 不受影响。' -ForegroundColor Green
    Write-Host "如无需卸载脚本和说明，可手动删除 $root"
    exit 0
} catch {
    Write-Host ('卸载未完成：' + $_.Exception.Message) -ForegroundColor Red
    exit 1
}
