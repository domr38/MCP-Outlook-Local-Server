/**
 * MCP Outlook HTTP Bridge - Version améliorée
 * Expose le serveur MCP Outlook via HTTP pour WSL/Claude CLI
 * Avec gestion d'erreurs robuste et monitoring de santé
 */

import express from 'express';
import cors from 'cors';
import { spawn } from 'child_process';
import path from 'path';
import { fileURLToPath } from 'url';
import fs from 'fs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = 3001;
const MCP_RESTART_DELAY = 2000; // 2 secondes
const MAX_RESTART_ATTEMPTS = 5;

app.use(cors());
app.use(express.json({ limit: '10mb' })); // Support des gros attachments

// État du processus MCP
let mcpProcess = null;
let mcpStartTime = null;
let restartAttempts = 0;
let isShuttingDown = false;

// Démarrer le serveur MCP avec gestion d'erreurs améliorée
function startMCPServer(debugMode = false) {
    const scriptPath = path.join(__dirname, 'mcp-outlook-local.js');
    
    // Vérifier que le script existe
    if (!fs.existsSync(scriptPath)) {
        console.error(`[HTTP Bridge] ❌ Script MCP non trouvé: ${scriptPath}`);
        return null;
    }

    console.log(`[HTTP Bridge] 🚀 Démarrage du serveur MCP...`);
    console.log(`[HTTP Bridge] Script: ${scriptPath}`);
    if (debugMode) {
        console.log(`[HTTP Bridge] 🔍 Mode DEBUG activé`);
    }
    
    const args = [scriptPath];
    if (debugMode) {
        args.push('--debug');
    }
    
    mcpProcess = spawn('node', args, {
        stdio: ['pipe', 'pipe', 'pipe'],
        env: { ...process.env }
    });

    mcpStartTime = Date.now();

    mcpProcess.on('error', (error) => {
        console.error(`[HTTP Bridge] ❌ Erreur MCP:`, error);
        mcpProcess = null;
        
        // Tentative de redémarrage automatique
        if (!isShuttingDown && restartAttempts < MAX_RESTART_ATTEMPTS) {
            restartAttempts++;
            console.log(`[HTTP Bridge] 🔄 Tentative de redémarrage ${restartAttempts}/${MAX_RESTART_ATTEMPTS} dans ${MCP_RESTART_DELAY/1000}s...`);
            setTimeout(() => {
                if (!isShuttingDown) {
                    startMCPServer();
                }
            }, MCP_RESTART_DELAY);
        }
    });

    mcpProcess.on('exit', (code, signal) => {
        const uptime = mcpStartTime ? Date.now() - mcpStartTime : 0;
        console.log(`[HTTP Bridge] 🔽 Processus MCP terminé (code: ${code}, signal: ${signal}, uptime: ${uptime}ms)`);
        mcpProcess = null;
        mcpStartTime = null;
        
        // Auto-restart si le processus a tourné plus de 5 secondes (évite les restart loops)
        if (!isShuttingDown && code !== 0 && uptime > 5000 && restartAttempts < MAX_RESTART_ATTEMPTS) {
            restartAttempts++;
            console.log(`[HTTP Bridge] 🔄 Redémarrage automatique ${restartAttempts}/${MAX_RESTART_ATTEMPTS} dans ${MCP_RESTART_DELAY/1000}s...`);
            setTimeout(() => {
                if (!isShuttingDown) {
                    startMCPServer();
                }
            }, MCP_RESTART_DELAY);
        } else if (uptime > 5000) {
            // Reset counter si le processus a bien tourné
            restartAttempts = 0;
        }
    });

    mcpProcess.stdout.on('data', (data) => {
        // Ne pas logger le stdout normal pour éviter le spam
        // console.log('[MCP stdout]', data.toString().trim());
    });

    mcpProcess.stderr.on('data', (data) => {
        const message = data.toString().trim();
        if (message.includes('[MCP Outlook]')) {
            console.log(`[MCP] ${message.replace('[MCP Outlook]', '')}`);
        }
    });

    console.log(`[HTTP Bridge] ✅ Serveur MCP démarré (PID: ${mcpProcess.pid})`);
    return mcpProcess;
}

// Fonction pour envoyer une requête MCP et obtenir la réponse
function sendMCPRequest(request) {
    return new Promise((resolve, reject) => {
        if (!mcpProcess) {
            startMCPServer();
            // Attendre un peu que le serveur démarre
            setTimeout(() => sendMCPRequestInternal(request, resolve, reject), 1000);
        } else {
            sendMCPRequestInternal(request, resolve, reject);
        }
    });
}

function sendMCPRequestInternal(request, resolve, reject) {
    let responseData = '';
    let timeoutId;
    const requestId = request.id;

    const cleanup = () => {
        if (timeoutId) clearTimeout(timeoutId);
        mcpProcess.stdout.removeAllListeners('data');
        mcpProcess.stderr.removeAllListeners('data');
    };

    // Vérifier que le processus MCP est toujours actif
    if (!mcpProcess || mcpProcess.killed) {
        reject(new Error('Processus MCP non disponible'));
        return;
    }

    // Timeout de 30 secondes
    timeoutId = setTimeout(() => {
        cleanup();
        console.error(`[HTTP Bridge] ⏰ Timeout pour la requête ${requestId}`);
        reject(new Error(`Timeout après 30 secondes pour la requête ${requestId}`));
    }, 30000);

    const dataHandler = (data) => {
        responseData += data.toString();
        // Essayer de parser chaque ligne comme JSON
        const lines = responseData.split('\n');
        for (const line of lines) {
            if (line.trim()) {
                try {
                    const parsed = JSON.parse(line);
                    // Vérifier que c'est la bonne réponse
                    if (parsed.id === requestId || !requestId) {
                        cleanup();
                        console.log(`[HTTP Bridge] ✅ Réponse reçue pour la requête ${requestId}`);
                        resolve(parsed);
                        return;
                    }
                } catch (e) {
                    // Pas encore une ligne JSON complète
                }
            }
        }
    };

    const errorHandler = (data) => {
        const errorMessage = data.toString().trim();
        if (!errorMessage.includes('[MCP Outlook]')) {
            console.error(`[HTTP Bridge] MCP Error: ${errorMessage}`);
        }
    };

    mcpProcess.stdout.on('data', dataHandler);
    mcpProcess.stderr.on('data', errorHandler);

    mcpProcess.on('exit', () => {
        cleanup();
        reject(new Error('Processus MCP terminé de manière inattendue'));
    });

    // Envoyer la requête
    try {
        const requestString = JSON.stringify(request) + '\n';
        console.log(`[HTTP Bridge] 📤 Envoi requête ${requestId}: ${request.method}`);
        mcpProcess.stdin.write(requestString);
    } catch (error) {
        cleanup();
        reject(new Error(`Erreur lors de l'envoi de la requête: ${error.message}`));
    }
}

// Routes HTTP

// Middleware de logging des requêtes
app.use((req, res, next) => {
    const timestamp = new Date().toISOString();
    console.log(`[HTTP Bridge] 📥 ${req.method} ${req.path} - ${timestamp}`);
    if (req.body && Object.keys(req.body).length > 0) {
        console.log(`[HTTP Bridge] Body:`, JSON.stringify(req.body, null, 2).slice(0, 500));
    }
    next();
});

// Liste des outils disponibles
app.get('/tools', async (req, res) => {
    try {
        if (!mcpProcess) {
            return res.status(503).json({ 
                error: 'Processus MCP non disponible',
                code: 'MCP_NOT_RUNNING',
                message: 'Le serveur MCP Outlook n\'est pas en cours d\'exécution'
            });
        }

        const request = {
            jsonrpc: '2.0',
            id: Date.now(),
            method: 'tools/list'
        };
        
        const response = await sendMCPRequest(request);
        res.json(response);
    } catch (error) {
        console.error(`[HTTP Bridge] ❌ Erreur /tools:`, error.message);
        res.status(500).json({ 
            error: error.message,
            code: 'TOOLS_LIST_ERROR',
            timestamp: new Date().toISOString()
        });
    }
});

// Exécuter un outil
app.post('/tools/:toolName', async (req, res) => {
    try {
        const { toolName } = req.params;
        const toolArguments = req.body || {};

        if (!mcpProcess) {
            return res.status(503).json({ 
                error: 'Processus MCP non disponible',
                code: 'MCP_NOT_RUNNING',
                message: 'Le serveur MCP Outlook n\'est pas en cours d\'exécution. Veuillez redémarrer le bridge.'
            });
        }

        console.log(`[HTTP Bridge] 🔧 Exécution de l'outil: ${toolName}`);

        const request = {
            jsonrpc: '2.0',
            id: Date.now(),
            method: 'tools/call',
            params: {
                name: toolName,
                arguments: toolArguments
            }
        };

        const response = await sendMCPRequest(request);
        
        if (response.error) {
            console.error(`[HTTP Bridge] ❌ Erreur outil ${toolName}:`, response.error);
        } else {
            console.log(`[HTTP Bridge] ✅ Outil ${toolName} exécuté avec succès`);
        }
        
        res.json(response);
    } catch (error) {
        console.error(`[HTTP Bridge] ❌ Erreur /tools/${req.params.toolName}:`, error.message);
        res.status(500).json({ 
            error: error.message,
            code: 'TOOL_EXECUTION_ERROR',
            tool: req.params.toolName,
            timestamp: new Date().toISOString()
        });
    }
});

// Status du serveur avec plus de détails
app.get('/status', (req, res) => {
    const uptime = mcpStartTime ? Date.now() - mcpStartTime : 0;
    res.json({
        status: 'running',
        bridge: {
            port: PORT,
            uptime: process.uptime()
        },
        mcpProcess: {
            status: mcpProcess ? 'running' : 'stopped',
            pid: mcpProcess ? mcpProcess.pid : null,
            uptime: uptime,
            restartAttempts: restartAttempts,
            startTime: mcpStartTime
        },
        system: {
            node: process.version,
            platform: process.platform,
            arch: process.arch,
            memory: process.memoryUsage()
        },
        timestamp: new Date().toISOString()
    });
});

// Endpoint pour redémarrer le processus MCP manuellement
app.post('/restart', (req, res) => {
    console.log('[HTTP Bridge] 🔄 Redémarrage manuel du processus MCP');
    
    if (mcpProcess) {
        mcpProcess.kill('SIGTERM');
        setTimeout(() => {
            if (mcpProcess) {
                mcpProcess.kill('SIGKILL');
            }
        }, 5000);
    }
    
    setTimeout(() => {
        restartAttempts = 0; // Reset counter
        startMCPServer();
        res.json({ message: 'Redémarrage en cours...', timestamp: new Date().toISOString() });
    }, 1000);
});

// Démarrer le serveur HTTP
app.listen(PORT, '0.0.0.0', () => {
    console.log(`[HTTP Bridge] Serveur démarré sur le port ${PORT}`);
    console.log(`[HTTP Bridge] Endpoints disponibles:`);
    console.log(`  GET  http://localhost:${PORT}/status`);
    console.log(`  GET  http://localhost:${PORT}/tools`);
    console.log(`  POST http://localhost:${PORT}/tools/{toolName}`);
    
    // Démarrer le serveur MCP au lancement
    // Vérifier si l'argument --debug est passé
    const debugMode = process.argv.includes('--debug');
    startMCPServer(debugMode);
});

// Gestion gracieuse de l'arrêt
function gracefulShutdown(signal) {
    console.log(`\n[HTTP Bridge] 🛑 Signal ${signal} reçu, arrêt en cours...`);
    isShuttingDown = true;
    
    if (mcpProcess) {
        console.log('[HTTP Bridge] 🔽 Arrêt du processus MCP...');
        mcpProcess.kill('SIGTERM');
        
        // Force kill après 5 secondes
        setTimeout(() => {
            if (mcpProcess && !mcpProcess.killed) {
                console.log('[HTTP Bridge] 💀 Force kill du processus MCP');
                mcpProcess.kill('SIGKILL');
            }
        }, 5000);
    }
    
    // Fermer le serveur HTTP
    setTimeout(() => {
        console.log('[HTTP Bridge] 👋 Au revoir!');
        process.exit(0);
    }, 1000);
}

process.on('SIGINT', () => gracefulShutdown('SIGINT'));
process.on('SIGTERM', () => gracefulShutdown('SIGTERM'));

// Gestion des erreurs non capturées
process.on('uncaughtException', (error) => {
    console.error('[HTTP Bridge] 💥 Erreur non capturée:', error);
    gracefulShutdown('uncaughtException');
});

process.on('unhandledRejection', (reason, promise) => {
    console.error('[HTTP Bridge] 💥 Promesse rejetée non gérée:', reason);
    gracefulShutdown('unhandledRejection');
});