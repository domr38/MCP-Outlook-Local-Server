# Instructions pour Claude Code

## 🔧 Configuration MCP Outlook

Ce projet utilise un serveur MCP Outlook pour accéder aux emails via COM automation Windows depuis WSL.

## 🚀 Démarrage rapide

### 1. Démarrer le bridge HTTP (requis)
**Sur Windows** - Ouvrir un terminal dans ce dossier et exécuter :
```bash
npm run bridge
```

Le bridge devrait afficher :
```
[HTTP Bridge] Serveur démarré sur le port 3001
[HTTP Bridge] Endpoints disponibles:
  GET  http://localhost:3001/status
  GET  http://localhost:3001/tools  
  POST http://localhost:3001/tools/{toolName}
Serveur MCP démarré
```

### 2. Le client WSL se connecte automatiquement
Le client WSL (`mcp-outlook-wsl-client.js`) se connecte automatiquement au bridge et expose les outils MCP à Claude Code.

## 📧 Outils MCP Outlook disponibles

### `list_emails`
**Description :** Récupère les emails d'un dossier Outlook  
**Paramètres :**
- `folder` : `"inbox"` | `"sent"` | `"drafts"` (défaut: "inbox")  
- `top` : nombre d'emails à récupérer (défaut: 20, max: 200)
- `query` : filtre optionnel sur l'objet/expéditeur (case-insensitive)

**Exemples d'usage :**
- Dernier email : `{"folder": "inbox", "top": 1}`
- 10 derniers emails : `{"folder": "inbox", "top": 10}`
- Emails envoyés : `{"folder": "sent", "top": 5}`
- Recherche : `{"folder": "inbox", "query": "Google Cloud", "top": 5}`

### `send_email`
**Description :** Envoie un email via Outlook  
**Paramètres requis :**
- `to` : destinataires (séparés par virgule/point-virgule)
- `subject` : objet de l'email

**Paramètres optionnels :**
- `body` : corps de l'email
- `html` : `true` pour du contenu HTML (défaut: `false`)
- `cc` : destinataires en copie
- `bcc` : destinataires en copie cachée
- `attachments` : array de chemins absolus vers les fichiers
- `draft` : `true` pour sauver en brouillon (défaut: `false`)

**Exemple :**
```json
{
  "to": "example@company.com",
  "subject": "Test email",
  "body": "Bonjour,\n\nCeci est un test.\n\nCordialement",
  "cc": "manager@company.com"
}
```

### `list_events`
**Description :** Liste les événements du calendrier  
**Paramètres requis :**
- `start` : date de début (format ISO : "2024-08-23T00:00:00.000Z")
- `end` : date de fin (format ISO : "2024-08-24T23:59:59.000Z")

**Paramètres optionnels :**
- `top` : nombre max d'événements (défaut: 50, max: 500)

### `create_event`
**Description :** Crée un événement/meeting dans le calendrier  
**Paramètres requis :**
- `subject` : titre de l'événement
- `start` : date/heure de début (format ISO)
- `end` : date/heure de fin (format ISO)

**Paramètres optionnels :**
- `location` : lieu
- `body` : description/notes
- `requiredAttendees` : array d'emails des participants
- `asMeeting` : `true` pour créer une réunion avec invitations (défaut: `true`)

## 🎯 Mappings des requêtes courantes

| Requête utilisateur | Outil MCP | Paramètres |
|---------------------|-----------|------------|
| "Quel est le dernier email outlook reçu ?" | `list_emails` | `{"folder": "inbox", "top": 1}` |
| "Montre-moi les 5 derniers emails" | `list_emails` | `{"folder": "inbox", "top": 5}` |
| "Cherche les emails de Google dans ma boîte" | `list_emails` | `{"folder": "inbox", "query": "Google", "top": 10}` |
| "Envoie un email à john@company.com" | `send_email` | `{"to": "john@company.com", "subject": "...", "body": "..."}` |
| "Mes réunions de demain" | `list_events` | Utiliser dates ISO pour demain |
| "Crée une réunion à 14h" | `create_event` | Avec start/end en ISO + participants |

## 🔍 Détection automatique des problèmes

Le client WSL détecte automatiquement si le bridge HTTP est disponible :

- ✅ **Bridge disponible** : Tous les outils Outlook fonctionnent normalement
- ❌ **Bridge indisponible** : Affiche des instructions pour le démarrer
- 🔄 **Reconnexion automatique** : Vérifie périodiquement et se reconnecte

## 🏗️ Architecture technique

```
Claude Code (WSL) 
    ↓ (stdio MCP)
mcp-outlook-wsl-client.js (WSL)
    ↓ (HTTP API: 172.30.48.1:3001)  
mcp-outlook-http-bridge.js (Windows)
    ↓ (stdio MCP)
mcp-outlook-local.js (Windows + COM automation)
    ↓ (COM)
Microsoft Outlook (Windows)
```

### Fichiers du projet :
- **`mcp-outlook-local.js`** : Serveur MCP utilisant COM automation (Windows uniquement)
- **`mcp-outlook-http-bridge.js`** : Bridge HTTP exposant le MCP local via API REST
- **`mcp-outlook-wsl-client.js`** : Client MCP pour WSL communicant avec le bridge HTTP

### Configuration réseau :
- **Bridge URL :** `http://172.30.48.1:3001`
- **Port :** 3001
- **Interface :** Accessible depuis WSL vers Windows

## 🐛 Résolution des problèmes

### Le bridge ne démarre pas
1. Vérifier que Node.js est installé sur Windows
2. Vérifier que les dépendances sont installées : `npm install`
3. Vérifier qu'Outlook est installé et configuré

### Erreurs COM
1. S'assurer qu'Outlook est ouvert et connecté
2. Vérifier que le profil Outlook est configuré
3. Redémarrer Outlook si nécessaire

### Client WSL ne se connecte pas
1. Vérifier que le bridge HTTP fonctionne : `curl http://172.30.48.1:3001/status`
2. Vérifier la connectivité réseau WSL → Windows
3. Le client se reconnectera automatiquement quand le bridge sera disponible

## ⚡ Optimisations

- **Cache des outils** : Les outils disponibles sont mis en cache pendant 30 secondes
- **Healthcheck périodique** : Vérification automatique toutes les minutes
- **Retry automatique** : 3 tentatives avec délai en cas d'échec
- **Timeout intelligent** : 5 secondes pour les healthchecks, 30 secondes pour les outils