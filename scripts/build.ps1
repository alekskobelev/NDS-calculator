<#
.SYNOPSIS
    Сборка исполняемого файла Калькулятор НДС PRO (PowerShell 5.1).
.DESCRIPTION
    Запускает unit-тесты, проверяет наличие ресурсов и собирает dist\nds_calculator_pro.exe
    через PyInstaller с использованием nds_calculator_pro.spec.
#>
[CmdletBinding()]
param(
    [string]$PythonExe = "",
    [switch]$SkipTests
)

$ErrorActionPreference = "Stop"

$RepoRoot = Split-Path -Parent $PSScriptRoot
Push-Location $RepoRoot

try {
    if ([string]::IsNullOrWhiteSpace($PythonExe)) {
        $ParentVenv = Join-Path (Split-Path -Parent $RepoRoot) ".venv\Scripts\python.exe"
        $LocalVenv = Join-Path $RepoRoot ".venv\Scripts\python.exe"
        if (Test-Path $ParentVenv) {
            $PythonExe = $ParentVenv
        } elseif (Test-Path $LocalVenv) {
            $PythonExe = $LocalVenv
        } else {
            $Cmd = Get-Command python -ErrorAction SilentlyContinue
            if ($null -eq $Cmd) {
                throw "Не найден интерпретатор Python (.venv или python в PATH)."
            }
            $PythonExe = $Cmd.Source
        }
    }

    if (-not (Test-Path $PythonExe)) {
        throw "Указанный Python не найден: $PythonExe"
    }

    $RequiredFiles = @(
        "nds_calculator_pro.py",
        "nds_calculator_pro.spec",
        "assets\app.ico",
        "packaging\version_info.txt"
    )
    foreach ($RelPath in $RequiredFiles) {
        $FullPath = Join-Path $RepoRoot $RelPath
        if (-not (Test-Path $FullPath)) {
            throw "Не найден обязательный файл сборки: $RelPath"
        }
    }

    Write-Host "Используется Python: $PythonExe" -ForegroundColor Cyan

    if (-not $SkipTests) {
        Write-Host "`n[1/2] Запуск автотестов..." -ForegroundColor Yellow
        & $PythonExe -m unittest discover -s tests -v
        if ($LASTEXITCODE -ne 0) {
            Write-Error "Автотесты завершились с ошибкой (код $LASTEXITCODE). Сборка остановлена."
            exit $LASTEXITCODE
        }
    } else {
        Write-Host "`n[1/2] Автотесты пропущены (-SkipTests)." -ForegroundColor DarkYellow
    }

    Write-Host "`n[2/2] Сборка .exe через PyInstaller..." -ForegroundColor Yellow
    & $PythonExe -m PyInstaller --clean --noconfirm nds_calculator_pro.spec
    if ($LASTEXITCODE -ne 0) {
        Write-Error "PyInstaller завершился с ошибкой (код $LASTEXITCODE)."
        exit $LASTEXITCODE
    }

    $ExePath = Join-Path $RepoRoot "dist\nds_calculator_pro.exe"
    if (-not (Test-Path $ExePath)) {
        throw "Ожидаемый файл не создан: $ExePath"
    }

    $FileInfo = Get-Item $ExePath
    $Hash = (Get-FileHash -Path $ExePath -Algorithm SHA256).Hash
    Write-Host "`nСборка успешно завершена:" -ForegroundColor Green
    Write-Host "  Файл:   $($FileInfo.FullName)"
    Write-Host "  Размер: $([math]::Round($FileInfo.Length / 1MB, 2)) МБ ($($FileInfo.Length) байт)"
    Write-Host "  SHA256: $Hash"
}
finally {
    Pop-Location
}
