#!/bin/bash

# MCP Outlook - Script d'installation automatique pour Linux/Mac
# Usage: ./install.sh

echo "🚀 Installation MCP Outlook pour Claude Code"
echo "=================================================="

# Couleurs
GREEN='\033[0;32m'
RED='\033[0;31m'
YELLOW='\033[1;33m'
CYAN='\033[0;36m'
NC='\033[0m' # No Color

# Fonctions d'affichage
success() { echo -e "${GREEN}✅ $1${NC}"; }
error() { echo -e "${RED}❌ $1${NC}"; }
warning() { echo -e "${YELLOW}⚠️  $1${NC}"; }
info() { echo -e "${CYAN}📋 $1${NC}"; }

# Vérification Node.js
info "Vérification des prérequis..."
if command -v node &> /dev/null; then
    NODE_VERSION=$(node --version)
    success "Node.js détecté: $NODE_VERSION"
else
    error "Node.js non trouvé. Installez-le depuis https://nodejs.org/"
    exit 1
fi

# Vérification Claude Code
if command -v claude &> /dev/null; then
    success "Claude Code détecté"
else
    warning "Claude Code non détecté dans PATH"
fi

# Détection de l'environnement
if [[ "$OSTYPE" == "linux-gnu"* ]]; then
    if grep -qi microsoft /proc/version 2>/dev/null; then
        ENVIRONMENT="WSL"
        info "Environnement détecté: WSL"
    else
        ENVIRONMENT="LINUX"
        info "Environnement détecté: Linux natif"
    fi
elif [[ "$OSTYPE" == "darwin"* ]]; then
    ENVIRONMENT="MAC"
    info "Environnement détecté: macOS"
else
    ENVIRONMENT="UNKNOWN"
    warning "Environnement non reconnu: $OSTYPE"
fi

# Installation des dépendances
info "Installation des dépendances npm..."
if npm install; then
    success "Dépendances installées avec succès"
else
    error "Erreur lors de l'installation npm"
    exit 1
fi

# Configuration selon l'environnement
CURRENT_PATH=$(pwd)
WSL_CLIENT_PATH="$CURRENT_PATH/mcp-outlook-wsl-client.js"

if [[ "$ENVIRONMENT" == "WSL" ]]; then
    # Configuration WSL
    info "Configuration pour WSL..."
    
    # Vérifier la connectivité Windows
    WINDOWS_IP=$(ip route show | grep default | awk '{print $3}')
    info "IP Windows détectée: $WINDOWS_IP"
    
    # Tester la connectivité au bridge
    info "Test de connectivité au bridge HTTP..."
    if curl -s --connect-timeout 5 "http://$WINDOWS_IP:3001/status" > /dev/null 2>&1; then
        success "Bridge HTTP accessible sur $WINDOWS_IP:3001"
    else
        warning "Bridge HTTP non accessible. Démarrez-le avec 'npm run bridge' dans Windows"
    fi
    
    # Ajouter le serveur MCP à Claude Code
    info "Configuration du serveur MCP dans Claude Code..."
    if claude mcp add outlook-wsl node "$WSL_CLIENT_PATH" 2>/dev/null; then
        success "Serveur MCP ajouté: outlook-wsl"
    else
        warning "Impossible d'ajouter automatiquement le serveur MCP"
        echo "Exécutez manuellement:"
        echo "  claude mcp add outlook-wsl node \"$WSL_CLIENT_PATH\""
    fi
    
elif [[ "$ENVIRONMENT" == "MAC" ]]; then
    # Configuration Mac (Claude Desktop)
    info "Configuration pour Claude Desktop sur Mac..."
    CLAUDE_CONFIG="$HOME/Library/Application Support/Claude/claude_desktop_config.json"
    
    warning "Configuration manuelle requise pour Mac:"
    echo "Ajoutez cette configuration dans $CLAUDE_CONFIG:"
    echo "{"
    echo "  \"mcpServers\": {"
    echo "    \"outlook-wsl\": {"
    echo "      \"command\": \"node\","
    echo "      \"args\": [\"$WSL_CLIENT_PATH\"]"
    echo "    }"
    echo "  }"
    echo "}"
    
else
    # Configuration Linux native
    info "Configuration pour Linux natif..."
    if claude mcp add outlook-wsl node "$WSL_CLIENT_PATH" 2>/dev/null; then
        success "Serveur MCP ajouté: outlook-wsl"
    else
        warning "Configuration manuelle requise"
    fi
fi

# Tests du système
info "Tests du système..."

# Test 1: Vérification des fichiers
if [[ -f "$WSL_CLIENT_PATH" ]]; then
    success "Client WSL trouvé"
else
    error "Client WSL manquant: $WSL_CLIENT_PATH"
fi

# Test 2: Syntaxe Node.js
if node -c "$WSL_CLIENT_PATH" 2>/dev/null; then
    success "Syntaxe JavaScript valide"
else
    error "Erreur de syntaxe dans le client WSL"
fi

# Test 3: Connexion MCP (si possible)
info "Test de connexion MCP..."
if command -v claude &> /dev/null; then
    if claude mcp list | grep -q "outlook-wsl"; then
        success "Serveur MCP configuré dans Claude Code"
    else
        warning "Serveur MCP non visible dans Claude Code"
    fi
fi

# Instructions finales
echo
success "Installation terminée !"
echo "=================================================="

echo
info "Configuration selon votre environnement:"

if [[ "$ENVIRONMENT" == "WSL" ]]; then
    echo "📋 Pour WSL:"
    echo "1. ✅ Dans Windows: npm run bridge"
    echo "2. ✅ Vérifier: claude mcp list"
    echo "3. ✅ Tester: 'Quel est le dernier email outlook reçu ?'"
    
elif [[ "$ENVIRONMENT" == "MAC" ]]; then
    echo "📋 Pour Mac:"
    echo "1. ✅ Configurer Claude Desktop manuellement (voir ci-dessus)"
    echo "2. ✅ Redémarrer Claude Desktop"
    echo "3. ✅ Dans Windows: npm run bridge"
    
else
    echo "📋 Configuration générique:"
    echo "1. ✅ claude mcp add outlook-wsl node \"$WSL_CLIENT_PATH\""
    echo "2. ✅ Dans Windows: npm run bridge"
fi

echo
info "Scripts de test disponibles:"
echo "• node test-mcp.js (test complet)"
echo "• node validate-integration.js (validation finale)"

echo
info "Documentation:"
echo "• README.md - Guide complet"
echo "• CLAUDE.md - Documentation pour Claude"

echo
success "Test rapide: 'Quel est le dernier email outlook reçu ?' dans Claude"

# Rendre le script exécutable
chmod +x "$0" 2>/dev/null

echo
success "Installation terminée avec succès ! 🚀"