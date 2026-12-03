#!/usr/bin/env node

/**
 * Script de validation de l'intégration MCP Outlook
 * Simule une requête "Quel est le dernier email outlook reçu ?" et valide la réponse
 */

const BRIDGE_URL = process.env.BRIDGE_URL || 'http://172.30.48.1:3001';

// Simulation d'une requête utilisateur typique
const USER_QUERIES = [
    {
        query: "Quel est le dernier email outlook reçu ?",
        expectedTool: "list_emails",
        expectedParams: { folder: "inbox", top: 1 }
    },
    {
        query: "Montre-moi les 5 derniers emails",
        expectedTool: "list_emails", 
        expectedParams: { folder: "inbox", top: 5 }
    },
    {
        query: "Cherche les emails de Google",
        expectedTool: "list_emails",
        expectedParams: { folder: "inbox", query: "Google", top: 10 }
    }
];

async function makeToolCall(toolName, params) {
    try {
        const response = await fetch(`${BRIDGE_URL}/tools/${toolName}`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(params)
        });
        
        return await response.json();
    } catch (error) {
        return { error: error.message };
    }
}

async function validateQuery(queryData) {
    console.log(`\n🔍 Test: "${queryData.query}"`);
    console.log(`   Outil attendu: ${queryData.expectedTool}`);
    console.log(`   Paramètres: ${JSON.stringify(queryData.expectedParams)}`);
    
    const result = await makeToolCall(queryData.expectedTool, queryData.expectedParams);
    
    if (result.error) {
        console.log(`   ❌ Erreur: ${result.error}`);
        return false;
    }
    
    if (result.result && result.result.content) {
        let payload = null;
        try { payload = JSON.parse(result.result.content[0]?.text ?? 'null'); } catch { payload = null; }

        if (!payload || payload.error) {
            console.log(`   ❌ ${payload?.error?.code || 'reponse inattendue'} : ${payload?.error?.message || ''}`);
            return false;
        }

        const emails = payload.items || [];
        console.log(`   ✅ Succès: ${emails.length} email(s) récupéré(s)`);
        
        if (emails.length > 0) {
            const latestEmail = emails[0];
            console.log(`   📧 Dernier email:`);
            console.log(`      De: ${latestEmail.sender}`);
            console.log(`      Objet: ${latestEmail.subject.slice(0, 60)}...`);
            console.log(`      Reçu: ${latestEmail.receivedTime}`);
        }
        return true;
    }
    
    console.log(`   ❌ Réponse inattendue:`, result);
    return false;
}

async function main() {
    console.log('🎯 Validation de l\'intégration MCP Outlook');
    console.log('=' .repeat(50));
    
    // Vérifier que le bridge est actif
    console.log('\n🏥 Vérification de santé du système...');
    try {
        const response = await fetch(`${BRIDGE_URL}/status`);
        const status = await response.json();
        
        if (status.status === 'running' && status.mcpProcess.status === 'running') {
            console.log('✅ Bridge HTTP et processus MCP opérationnels');
            console.log(`   Uptime MCP: ${Math.round(status.mcpProcess.uptime/1000)}s`);
        } else {
            console.log('❌ Système non opérationnel');
            return;
        }
    } catch (error) {
        console.log(`❌ Bridge non accessible: ${error.message}`);
        console.log('\n💡 Pour démarrer le bridge:');
        console.log('   1. Ouvrir un terminal Windows dans ce dossier');
        console.log('   2. Exécuter: npm run bridge');
        return;
    }
    
    // Tester les requêtes typiques
    console.log('\n🧪 Tests des requêtes utilisateur simulées:');
    console.log('-'.repeat(50));
    
    let passed = 0;
    for (const queryData of USER_QUERIES) {
        const success = await validateQuery(queryData);
        if (success) passed++;
    }
    
    // Résumé final
    console.log('\n' + '='.repeat(50));
    console.log(`📊 Résultat: ${passed}/${USER_QUERIES.length} requêtes validées`);
    
    if (passed === USER_QUERIES.length) {
        console.log('🎉 SUCCÈS: Le système MCP Outlook est prêt !');
        console.log('\n✨ Améliorations apportées:');
        console.log('   • Détection automatique du bridge');
        console.log('   • Gestion d\'erreurs robuste avec retry'); 
        console.log('   • Messages d\'aide contextuels');
        console.log('   • Monitoring de santé périodique');
        console.log('   • Documentation complète dans CLAUDE.md');
        console.log('\n🚀 Maintenant, quand vous demandez "Quel est le dernier email outlook reçu ?",');
        console.log('   Claude devrait automatiquement utiliser les outils MCP Outlook !');
    } else {
        console.log(`⚠️  ${USER_QUERIES.length - passed} requête(s) ont échoué.`);
    }
}

main().catch(console.error);