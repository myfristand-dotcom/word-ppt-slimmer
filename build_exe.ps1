$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

if (-not (Test-Path "assets\icon.ico")) {
    throw "缺少 assets\icon.ico"
}

python -m PyInstaller --noconfirm --clean --onefile --windowed `
    --name "WordPPTPDF瘦身工具_v1.1" `
    --icon "assets\icon.ico" `
    --add-data "assets\icon.ico;assets" `
    --collect-all pikepdf `
    --exclude-module PySide6.QtWebEngineCore `
    --exclude-module PySide6.QtWebEngineWidgets `
    --exclude-module PySide6.QtQml `
    --exclude-module PySide6.QtQuick `
    --exclude-module PySide6.Qt3DCore `
    --exclude-module PySide6.QtMultimedia `
    main.py

Write-Host "打包完成：dist\WordPPTPDF瘦身工具_v1.1.exe"
