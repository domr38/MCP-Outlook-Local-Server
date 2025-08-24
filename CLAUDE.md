# Instructions pour Claude Code

## 🔧 Configuration MCP Outlook

Ce projet utilise un serveur MCP Outlook pour accéder aux emails via COM automation Windows depuis WSL.

## 🚀 Démarrage rapide

### 1. Démarrer le bridge HTTP (requis)
**Sur Windows** - Ouvrir un terminal dans ce dossier et exécuter :
```bash
npm run bridge
```

**Pour le mode DEBUG avec outils de diagnostic :**
```bash
npm run bridge:debug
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
**Description :** Récupère les emails d'un dossier Outlook avec filtres avancés  
**Paramètres :**
- `folder` : `"inbox"` | `"sent"` | `"drafts"` (défaut: "inbox")  
- `top` : nombre d'emails à récupérer (défaut: 20, max: 200)
- `query` : filtre optionnel sur l'objet/expéditeur (case-insensitive)
- `profile` : nom du profil Outlook (ex: "compte.pro@entreprise.com")
- `unreadOnly` : `true` pour ne récupérer que les emails non lus (défaut: false)
- `fromSender` : filtrer par expéditeur spécifique (email ou nom)

**Exemples d'usage :**
- Dernier email : `{"folder": "inbox", "top": 1}`
- Emails pro non lus : `{"folder": "inbox", "profile": "compte.pro@entreprise.com", "unreadOnly": true}`
- Emails de Google : `{"folder": "inbox", "fromSender": "google.com", "top": 10}`
- Recherche dans profil spécifique : `{"folder": "inbox", "profile": "compte.pro@entreprise.com", "query": "réunion"}`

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
- `profile` : nom du profil Outlook à utiliser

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
- `profile` : nom du profil Outlook à utiliser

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
- `profile` : nom du profil Outlook à utiliser

## 🔍 Outils de diagnostic

Ces outils sont maintenant toujours disponibles pour diagnostiquer les problèmes de configuration Outlook :

### `list_accounts`
**Description :** Liste tous les comptes/stores Outlook configurés  
**Paramètres :** Aucun  
**Usage :** Permet d'identifier tous les profils/comptes disponibles

### `list_folders`  
**Description :** Liste tous les dossiers Outlook avec le nombre d'emails non lus  
**Paramètres optionnels :**
- `profile` : nom du profil Outlook à analyser

**Usage :** Affiche l'arborescence complète des dossiers et aide à identifier où se trouvent les emails non lus

### `scan_unread_emails`
**Description :** Scanne récursivement tous les dossiers pour trouver les emails non lus  
**Paramètres optionnels :**
- `profile` : nom du profil Outlook à analyser
- `maxResults` : nombre maximum d'emails non lus à retourner (défaut: 50)

**Usage :** Recherche exhaustive de tous les emails non lus dans toute l'arborescence Outlook

### `list_emails_by_path`
**Description :** Liste les emails d'un dossier spécifique via son chemin complet  
**Paramètres requis :**
- `folderPath` : chemin complet du dossier (ex: "user@email.com/Boîte de réception")

**Paramètres optionnels :**
- `top` : nombre d'emails à récupérer (défaut: 20, max: 200)
- `unreadOnly` : `true` pour les emails non lus uniquement
- `sortOrder` : "newest_first" ou "oldest_first"
- `profile` : nom du profil Outlook

## 🎯 Mappings des requêtes courantes

| Requête utilisateur | Outil MCP | Paramètres |
|---------------------|-----------|------------|
| "Quel est le dernier email outlook reçu ?" | `list_emails` | `{"folder": "inbox", "top": 1}` |
| "Montre-moi mes emails non lus" | `list_emails` | `{"folder": "inbox", "unreadOnly": true}` |
| "Emails pro non lus" | `list_emails` | `{"folder": "inbox", "profile": "compte.pro@entreprise.com", "unreadOnly": true}` |
| "Cherche les emails de Pierre" | `list_emails` | `{"folder": "inbox", "fromSender": "Pierre", "top": 10}` |
| "Envoie un email depuis mon compte pro" | `send_email` | `{"to": "...", "subject": "...", "profile": "compte.pro@entreprise.com"}` |
| "Mes réunions de demain sur calendrier pro" | `list_events` | Dates ISO + `{"profile": "compte.pro@entreprise.com"}` |
| "Liste tous mes comptes Outlook" | `list_accounts` | `{}` |
| "Montre-moi tous les dossiers avec des emails non lus" | `list_folders` | `{}` |
| "Scanne tous mes emails non lus dans tous les dossiers" | `scan_unread_emails` | `{}` |
| "Liste les emails du dossier spécifique X" | `list_emails_by_path` | `{"folderPath": "chemin/vers/dossier"}` |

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