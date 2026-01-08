# ============================================================================
# SETUP SKRIPT (PowerShell) - Automatická inštalácia závislostí
# ============================================================================

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Instalacia zavislosti pre Converter" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Skontrolujeme, ci je Python dostupny
$pythonCmd = $null

if (Get-Command python -ErrorAction SilentlyContinue) {
    $pythonCmd = "python"
    Write-Host "✅ Python najdeny (python)" -ForegroundColor Green
} elseif (Get-Command py -ErrorAction SilentlyContinue) {
    $pythonCmd = "py"
    Write-Host "✅ Python najdeny (py launcher)" -ForegroundColor Green
} else {
    Write-Host "❌ CHYBA: Python nie je nainstalovany alebo nie je v PATH!" -ForegroundColor Red
    Write-Host "📦 Nainstalujte Python z https://www.python.org/downloads/" -ForegroundColor Yellow
    Read-Host "Stlacte Enter pre ukoncenie"
    exit 1
}

Write-Host ""

# Aktualizujeme pip
Write-Host "📦 Aktualizujem pip..." -ForegroundColor Yellow
& $pythonCmd -m pip install --upgrade pip --quiet
if ($LASTEXITCODE -ne 0) {
    Write-Host "⚠️  Varovanie: Nepodarilo sa aktualizovat pip" -ForegroundColor Yellow
}

Write-Host ""
Write-Host "📦 Instalujem zavislosti z requirements.txt..." -ForegroundColor Yellow
& $pythonCmd -m pip install -r requirements.txt

if ($LASTEXITCODE -eq 0) {
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host "✅ Instalacia dokoncena uspesne!" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Green
} else {
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Red
    Write-Host "❌ CHYBA pri instalacii!" -ForegroundColor Red
    Write-Host "========================================" -ForegroundColor Red
    Read-Host "Stlacte Enter pre ukoncenie"
    exit 1
}

Write-Host ""
Read-Host "Stlacte Enter pre ukoncenie"


















