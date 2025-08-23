/**
 * Client MCP pour WSL - Communique avec le HTTP Bridge
 * Version améliorée avec détection automatique du bridge et gestion d'erreurs robuste
 */

import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { CallToolRequestSchema, ListToolsRequestSchema } from "@modelcontextprotocol/sdk/types.js";

const BRIDGE_URL = 'http://172.30.48.1:3001';
const HEALTHCHECK_TIMEOUT = 5000; // 5 secondes
const RETRY_ATTEMPTS = 3;
const RETRY_DELAY = 1000; // 1 seconde

const server = new Server(
    {
        name: "outlook-wsl-client",
        version: "1.1.0",
    },
    {
        capabilities: {
            tools: {},
        },
    }
);

// Cache des outils disponibles et état du bridge
let availableTools = null;
let bridgeStatus = 'unknown'; // 'healthy', 'unhealthy', 'unknown'
let lastHealthCheck = 0;

// Fonction pour vérifier l'état du bridge avec timeout
async function checkBridgeHealth() {
    const now = Date.now();
    // Cache le healthcheck pendant 30 secondes
    if (now - lastHealthCheck < 30000 && bridgeStatus === 'healthy') {
        return bridgeStatus === 'healthy';
    }
    
    try {
        const controller = new AbortController();
        const timeoutId = setTimeout(() => controller.abort(), HEALTHCHECK_TIMEOUT);
        
        const response = await fetch(`${BRIDGE_URL}/status`, {
            signal: controller.signal
        });
        clearTimeout(timeoutId);
        
        if (response.ok) {
            const status = await response.json();
            bridgeStatus = 'healthy';
            lastHealthCheck = now;
            console.error(`[WSL Client] Bridge is healthy: ${JSON.stringify(status)}`);
            return true;
        } else {
            bridgeStatus = 'unhealthy';
            lastHealthCheck = now;
            return false;
        }
    } catch (error) {
        bridgeStatus = 'unhealthy';
        lastHealthCheck = now;
        console.error(`[WSL Client] Bridge health check failed: ${error.message}`);
        return false;
    }
}

// Récupérer les outils disponibles depuis le bridge
async function fetchAvailableTools() {
    // Vérifier d'abord la santé du bridge
    const isBridgeHealthy = await checkBridgeHealth();
    if (!isBridgeHealthy) {
        console.error('[WSL Client] Bridge not available - cannot fetch tools');
        return [];
    }

    try {
        const response = await fetch(`${BRIDGE_URL}/tools`);
        const data = await response.json();
        if (data.result && data.result.tools) {
            availableTools = data.result.tools;
            console.error(`[WSL Client] Successfully fetched ${data.result.tools.length} tools`);
            return data.result.tools;
        }
        return [];
    } catch (error) {
        console.error('[WSL Client] Erreur lors de la récupération des outils:', error.message);
        bridgeStatus = 'unhealthy';
        return [];
    }
}

// Fonction avec retry automatique
async function fetchWithRetry(url, options = {}, attempts = RETRY_ATTEMPTS) {
    for (let i = 0; i < attempts; i++) {
        try {
            const response = await fetch(url, options);
            if (response.ok) {
                return response;
            }
            throw new Error(`HTTP ${response.status}: ${response.statusText}`);
        } catch (error) {
            console.error(`[WSL Client] Attempt ${i + 1}/${attempts} failed: ${error.message}`);
            
            if (i === attempts - 1) {
                throw error; // Dernière tentative, on propage l'erreur
            }
            
            // Attendre avant de retry
            await new Promise(resolve => setTimeout(resolve, RETRY_DELAY));
        }
    }
}

// Handler pour lister les outils
server.setRequestHandler(ListToolsRequestSchema, async () => {
    if (!availableTools) {
        await fetchAvailableTools();
    }
    
    // Si toujours pas d'outils et bridge indisponible, retourner des outils d'aide
    if (!availableTools || availableTools.length === 0) {
        if (bridgeStatus === 'unhealthy') {
            return {
                tools: [
                    {
                        name: "bridge_status",
                        description: "Vérifier l'état du bridge HTTP MCP Outlook et obtenir des instructions",
                        inputSchema: {
                            type: "object",
                            properties: {},
                            required: []
                        }
                    }
                ]
            };
        }
    }
    
    return {
        tools: availableTools || []
    };
});

// Handler pour appeler un outil
server.setRequestHandler(CallToolRequestSchema, async (request) => {
    const { name, arguments: args } = request.params;

    // Outil spécial pour vérifier le statut du bridge
    if (name === "bridge_status") {
        const isHealthy = await checkBridgeHealth();
        const statusMessage = isHealthy 
            ? "✅ Le bridge HTTP MCP Outlook fonctionne correctement."
            : `❌ Le bridge HTTP MCP Outlook n'est pas accessible.

**Pour résoudre ce problème :**

1. **Démarrer le bridge sur Windows :**
   Ouvrez un terminal Windows dans le dossier du projet et exécutez :
   \`\`\`
   npm run bridge
   \`\`\`

2. **Vérifier que le bridge fonctionne :**
   Le bridge devrait afficher :
   \`\`\`
   [HTTP Bridge] Serveur démarré sur le port 3001
   [HTTP Bridge] Endpoints disponibles:
     GET  http://localhost:3001/status
     GET  http://localhost:3001/tools  
     POST http://localhost:3001/tools/{toolName}
   Serveur MCP démarré
   \`\`\`

3. **Une fois démarré,** réessayez votre requête Outlook.

**Bridge URL:** ${BRIDGE_URL}
**Dernière vérification:** ${new Date(lastHealthCheck).toLocaleString() || 'Jamais'}`;

        return {
            content: [
                {
                    type: "text",
                    text: statusMessage
                }
            ]
        };
    }

    // Vérifier la santé du bridge avant chaque appel
    const isBridgeHealthy = await checkBridgeHealth();
    if (!isBridgeHealthy) {
        return {
            content: [
                {
                    type: "text",
                    text: `❌ Le bridge HTTP MCP Outlook n'est pas disponible.

**Pour utiliser les outils Outlook, démarrez le bridge :**
1. Ouvrez un terminal Windows dans le dossier du projet
2. Exécutez : \`npm run bridge\`
3. Réessayez votre requête

**Bridge URL:** ${BRIDGE_URL}`
                }
            ],
            isError: true
        };
    }

    try {
        console.error(`[WSL Client] Calling tool: ${name} with args:`, JSON.stringify(args, null, 2));
        
        const response = await fetchWithRetry(`${BRIDGE_URL}/tools/${name}`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
            },
            body: JSON.stringify(args || {})
        });

        const data = await response.json();
        
        if (data.result) {
            console.error(`[WSL Client] Tool ${name} executed successfully`);
            return data.result;
        } else if (data.error) {
            throw new Error(data.error.message || 'Erreur du serveur MCP');
        } else {
            throw new Error('Réponse inattendue du serveur');
        }
    } catch (error) {
        console.error(`[WSL Client] Tool execution failed: ${error.message}`);
        
        // Marquer le bridge comme indisponible en cas d'erreur
        bridgeStatus = 'unhealthy';
        
        return {
            content: [
                {
                    type: "text",
                    text: `❌ Erreur lors de l'exécution de l'outil "${name}": ${error.message}

**Vérifications à effectuer :**
1. Le bridge HTTP est-il démarré ? Exécutez : \`npm run bridge\`
2. Outlook est-il ouvert et configuré sur Windows ?
3. Réessayez dans quelques secondes

**Bridge URL:** ${BRIDGE_URL}`
                }
            ],
            isError: true
        };
    }
});

// Démarrer le serveur
async function run() {
    console.error('[WSL Client] Démarrage du client MCP pour WSL...');
    
    // Vérifier la connexion au bridge (sans sortir si échec)
    const isBridgeHealthy = await checkBridgeHealth();
    if (isBridgeHealthy) {
        console.error('[WSL Client] ✅ Bridge HTTP MCP Outlook connecté');
        // Précharger les outils
        await fetchAvailableTools();
    } else {
        console.error('[WSL Client] ⚠️  Bridge HTTP non disponible au démarrage');
        console.error('[WSL Client] Le serveur MCP fonctionnera en mode dégradé');
        console.error('[WSL Client] Démarrez le bridge avec: npm run bridge');
    }

    const transport = new StdioServerTransport();
    await server.connect(transport);
    console.error('[WSL Client] 🚀 Serveur MCP WSL démarré et prêt');
}

// Périodiquement vérifier la santé du bridge
setInterval(async () => {
    if (bridgeStatus !== 'healthy') {
        const wasHealthy = bridgeStatus === 'healthy';
        const isHealthy = await checkBridgeHealth();
        
        if (!wasHealthy && isHealthy) {
            console.error('[WSL Client] ✅ Bridge HTTP reconnecté, récupération des outils...');
            await fetchAvailableTools();
        }
    }
}, 60000); // Check every minute

run().catch((error) => {
    console.error('[WSL Client] ❌ Erreur fatale:', error);
    process.exit(1);
});