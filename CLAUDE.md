# Instructions pour Claude Code

## 🔧 Configuration MCP Outlook

Ce projet utilise un serveur MCP Outlook pour accéder aux emails via COM automation Windows depuis WSL.

La couche Outlook est en **PowerShell** : chaque opération lance un processus
PowerShell éphémère qui pilote COM et renvoie une ligne JSON. Aucun module
natif, donc `npm install` ne compile rien.

## 🚀 Démarrage rapide

### 1. Démarrer le bridge HTTP (requis)
**Sur Windows** - Ouvrir un terminal dans ce dossier et exécuter :
```bash
npm run bridge
```

**Pour un journal détaillé des appels PowerShell :**
```bash
npm run bridge:debug
```

Les outils de diagnostic sont disponibles en permanence — `--debug` ne change
que le niveau de journalisation.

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
- `profile` : compte Outlook — adresse SMTP (ex: "compte.pro@entreprise.com") ou nom affiché d'un store. Un profil inconnu renvoie l'erreur `PROFILE_NOT_FOUND` (pas de repli silencieux). Utiliser `list_accounts` pour connaître les valeurs valides.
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
**Description :** Liste les événements du calendrier. Les événements **à cheval** sur les bornes sont inclus (un rendez-vous commencé la veille et toujours en cours est retourné). Les récurrences sont développées.  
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

Toujours disponibles, quel que soit le mode de lancement :

### `list_accounts`
**Description :** Liste tous les comptes/stores Outlook configurés  
**Paramètres :** Aucun  
**Usage :** Permet d'identifier les valeurs acceptées par le paramètre `profile`  
**Retour :** `accounts` (les stores : `displayName`, `filePath`, `storeId`…) et `outlookAccounts` (les comptes : `smtpAddress`, `displayName`, `deliveryStore`…)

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
mcp-outlook-local.js (Windows) — schémas MCP + dispatch
    ↓ (JSON sur stdin/stdout)
src/outlook-ps.js — un processus PowerShell par opération
    ↓ (spawn)
powershell/outlook.ps1 — COM Outlook
    ↓ (COM)
Microsoft Outlook (Windows)
```

### Fichiers du projet :
- **`mcp-outlook-local.js`** : Serveur MCP (schémas des outils + dispatch)
- **`src/outlook-ps.js`** : Appel de PowerShell — file d'attente (un appel COM à la fois), timeouts, erreurs typées
- **`powershell/outlook.ps1`** : Dispatcher `-Action`, contrat JSON stdin → stdout
- **`powershell/lib/{common,mail,calendar,folders}.ps1`** : la logique COM
- **`mcp-outlook-http-bridge.js`** : Bridge HTTP exposant le MCP local via API REST
- **`mcp-outlook-wsl-client.js`** : Client MCP pour WSL communicant avec le bridge HTTP

### Tester la couche Outlook sans MCP

```powershell
npm test
```

Ou une action isolée, à la main :

```powershell
'{"folder":"inbox","top":3}' | powershell.exe -NoProfile -File .\powershell\outlook.ps1 -Action list_emails
```

### Codes d'erreur retournés par les outils

Un échec renvoie `isError: true` et un corps `{ "tool", "error": { "code", "message", "detail" } }` :

| Code | Signification |
|---|---|
| `OUTLOOK_NOT_AVAILABLE` | Outlook non installé, fermé ou COM inaccessible |
| `PROFILE_NOT_FOUND` | Le `profile` demandé ne correspond à aucun compte ni store (`detail` liste les valeurs valides) |
| `FOLDER_NOT_FOUND` | Chemin de dossier introuvable (voir `list_folders`) |
| `INVALID_ARGUMENT` | Paramètre manquant ou date non ISO 8601 |
| `SEND_FAILED` | Outlook a refusé l'envoi ou les invitations |
| `TIMEOUT` | Opération trop longue — Outlook attend peut-être une confirmation à l'écran |
| `PS_NOT_FOUND` / `PS_HOST_ERROR` | PowerShell introuvable ou réponse illisible |
| `COM_ERROR` | Erreur COM non classée |

### Champs de diagnostic dans les réponses

Les outils de lecture ajoutent, en plus des `items` :
- `scanned` : nombre d'éléments réellement parcourus
- `scanLimitReached` : `true` si la borne de sécurité (5000 éléments) a été atteinte — le résultat est alors partiel, et c'est dit explicitement
- `filters.appliedByOutlook` : filtres délégués à Outlook via `Items.Restrict` (le reste est filtré côté script)
- `profile` : compte effectivement utilisé

### Variables d'environnement

- `OUTLOOK_PS_EXE` : exécutable PowerShell (défaut `powershell.exe` ; `pwsh.exe` possible)
- `OUTLOOK_PS_DEBUG` : journal détaillé des appels PowerShell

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
4. Tester la couche directement : `echo '{}' | powershell.exe -NoProfile -File .\powershell\outlook.ps1 -Action ping`

### Note sur le format des dates des filtres calendrier
Outlook attend, dans un filtre `Restrict`, le format de date **de la locale
Windows** (ex. `26/11/2026 18:04` en fr-FR) et non un format US. Un format
inadapté est accepté sans erreur mais renvoie des résultats faux ou vides.
Le code tente la locale courante puis le format US invariant, et indique
dans la réponse (`dateFormatUsed`) lequel a fonctionné.

### Client WSL ne se connecte pas
1. Vérifier que le bridge HTTP fonctionne : `curl http://172.30.48.1:3001/status`
2. Vérifier la connectivité réseau WSL → Windows
3. Le client se reconnectera automatiquement quand le bridge sera disponible

## ⚡ Optimisations

- **Cache des outils** : Les outils disponibles sont mis en cache pendant 30 secondes
- **Healthcheck périodique** : Vérification automatique toutes les minutes
- **Retry automatique** : 3 tentatives avec délai en cas d'échec
- **Timeout intelligent** : 5 secondes pour les healthchecks, 30 secondes pour les outils