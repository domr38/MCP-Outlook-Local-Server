# MCP Outlook - Script d'installation automatique pour Windows
# Usage: .\install.ps1

Write-Host "🚀 Installation MCP Outlook pour Claude" -ForegroundColor Cyan
Write-Host "=" * 50 -ForegroundColor Cyan

# Vérification Node.js
Write-Host "`n📋 Vérification des prérequis..." -ForegroundColor Yellow
try {
    $nodeVersion = node --version
    Write-Host "✅ Node.js détecté: $nodeVersion" -ForegroundColor Green
} catch {
    Write-Host "❌ Node.js non trouvé. Téléchargez-le depuis https://nodejs.org/" -ForegroundColor Red
    exit 1
}

# Vérification Outlook
Write-Host "📧 Vérification d'Outlook..." -ForegroundColor Yellow
$outlook = Get-Process "OUTLOOK" -ErrorAction SilentlyContinue
if ($outlook) {
    Write-Host "✅ Outlook détecté (processus actif)" -ForegroundColor Green
} else {
    Write-Host "⚠️  Outlook non détecté. Assurez-vous qu'il est installé." -ForegroundColor Yellow
}

# Installation des dépendances
Write-Host "`n📦 Installation des dépendances npm..." -ForegroundColor Yellow
npm install
if ($LASTEXITCODE -ne 0) {
    Write-Host "❌ Erreur lors de l'installation npm" -ForegroundColor Red
    exit 1
}
Write-Host "✅ Dépendances installées avec succès" -ForegroundColor Green

# Test du serveur MCP
Write-Host "`n🧪 Test du serveur MCP..." -ForegroundColor Yellow
$testJob = Start-Job -ScriptBlock { 
    Set-Location $using:PWD
    timeout 10 npm start 2>&1
}
Start-Sleep -Seconds 5
$testOutput = Receive-Job $testJob
Stop-Job $testJob -ErrorAction SilentlyContinue
Remove-Job $testJob -ErrorAction SilentlyContinue

if ($testOutput -match "Server is running") {
    Write-Host "✅ Serveur MCP fonctionne correctement" -ForegroundColor Green
} else {
    Write-Host "❌ Problème avec le serveur MCP:" -ForegroundColor Red
    Write-Host $testOutput -ForegroundColor Red
}

# Test du bridge HTTP
Write-Host "`n🌉 Test du bridge HTTP..." -ForegroundColor Yellow
$bridgeJob = Start-Job -ScriptBlock { 
    Set-Location $using:PWD
    npm run bridge 2>&1
}
Start-Sleep -Seconds 3

try {
    $response = Invoke-WebRequest -Uri "http://localhost:3001/status" -TimeoutSec 5
    if ($response.StatusCode -eq 200) {
        Write-Host "✅ Bridge HTTP fonctionne sur le port 3001" -ForegroundColor Green
    }
} catch {
    Write-Host "⚠️  Bridge HTTP non accessible (normal si pas encore configuré)" -ForegroundColor Yellow
}

Stop-Job $bridgeJob -ErrorAction SilentlyContinue
Remove-Job $bridgeJob -ErrorAction SilentlyContinue

# Configuration Claude Desktop
Write-Host "`n⚙️ Configuration Claude Desktop..." -ForegroundColor Yellow
$claudeConfigPath = "$env:APPDATA\Claude\claude_desktop_config.json"
$currentPath = (Get-Location).Path
$mcpPath = Join-Path $currentPath "mcp-outlook-local.js"

$config = @{
    mcpServers = @{
        "outlook-local" = @{
            command = "node"
            args = @($mcpPath)
            env = @{}
        }
    }
} | ConvertTo-Json -Depth 3

if (Test-Path $claudeConfigPath) {
    Write-Host "📄 Fichier de configuration Claude existant trouvé" -ForegroundColor Yellow
    $backup = "$claudeConfigPath.backup-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
    Copy-Item $claudeConfigPath $backup
    Write-Host "💾 Sauvegarde créée: $backup" -ForegroundColor Green
}

# Créer le dossier si nécessaire
$claudeDir = Split-Path $claudeConfigPath -Parent
if (!(Test-Path $claudeDir)) {
    New-Item -Path $claudeDir -ItemType Directory -Force | Out-Null
}

$config | Out-File -FilePath $claudeConfigPath -Encoding UTF8
Write-Host "✅ Configuration Claude Desktop mise à jour:" -ForegroundColor Green
Write-Host "   Fichier: $claudeConfigPath" -ForegroundColor Gray
Write-Host "   Serveur: outlook-local" -ForegroundColor Gray
Write-Host "   Chemin: $mcpPath" -ForegroundColor Gray

# Instructions finales
Write-Host "`n🎉 Installation terminée !" -ForegroundColor Green
Write-Host "=" * 50 -ForegroundColor Cyan

Write-Host "`n📋 Prochaines étapes:" -ForegroundColor Yellow
Write-Host "1. ✅ Redémarrez Claude Desktop" -ForegroundColor White
Write-Host "2. ✅ Testez avec: 'Quel est le dernier email outlook reçu ?'" -ForegroundColor White

Write-Host "`n🔧 Pour Claude Code (WSL):" -ForegroundColor Yellow
Write-Host "1. Démarrez le bridge: npm run bridge" -ForegroundColor White
Write-Host "2. Dans WSL: claude mcp add outlook-wsl node '$mcpPath'.replace('\mcp-outlook-local.js', '\mcp-outlook-wsl-client.js')" -ForegroundColor White

Write-Host "`n🧪 Scripts de test disponibles:" -ForegroundColor Yellow
Write-Host "• node test-mcp.js (test complet)" -ForegroundColor White
Write-Host "• node validate-integration.js (validation finale)" -ForegroundColor White

Write-Host "`n📚 Documentation:" -ForegroundColor Yellow
Write-Host "• README.md - Guide complet" -ForegroundColor White
Write-Host "• CLAUDE.md - Documentation pour Claude" -ForegroundColor White

Write-Host "`n🎯 Test rapide:" -ForegroundColor Green
Write-Host "Une fois Claude redémarré, tapez: 'Quel est le dernier email outlook reçu ?'" -ForegroundColor White

Write-Host "`nInstallation terminée avec succès ! 🚀" -ForegroundColor Green