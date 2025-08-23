#!/usr/bin/env node

/**
 * Script de test pour le système MCP Outlook
 * Teste tous les scénarios possibles
 */

const BRIDGE_URL = 'http://172.30.48.1:3001';

async function makeRequest(endpoint, method = 'GET', body = null) {
    const options = {
        method,
        headers: {
            'Content-Type': 'application/json',
        }
    };
    
    if (body) {
        options.body = JSON.stringify(body);
    }
    
    try {
        const response = await fetch(`${BRIDGE_URL}${endpoint}`, options);
        const data = await response.json();
        return { success: response.ok, status: response.status, data };
    } catch (error) {
        return { success: false, error: error.message };
    }
}

async function runTests() {
    console.log('🧪 Tests du système MCP Outlook\n');
    
    let passed = 0;
    let failed = 0;
    
    // Test 1: Status du bridge
    console.log('📊 Test 1: Status du bridge HTTP');
    const statusTest = await makeRequest('/status');
    if (statusTest.success && statusTest.data.status === 'running') {
        console.log('✅ Bridge HTTP opérationnel');
        console.log(`   - MCP Process: ${statusTest.data.mcpProcess.status}`);
        console.log(`   - Uptime: ${Math.round(statusTest.data.mcpProcess.uptime/1000)}s`);
        passed++;
    } else {
        console.log('❌ Bridge HTTP non disponible');
        failed++;
    }
    
    // Test 2: Liste des outils
    console.log('\n🔧 Test 2: Récupération des outils');
    const toolsTest = await makeRequest('/tools');
    if (toolsTest.success && toolsTest.data.result && toolsTest.data.result.tools) {
        const tools = toolsTest.data.result.tools;
        console.log(`✅ ${tools.length} outils disponibles:`);
        tools.forEach(tool => console.log(`   - ${tool.name}: ${tool.description.slice(0, 50)}...`));
        passed++;
    } else {
        console.log('❌ Impossible de récupérer les outils');
        failed++;
    }
    
    // Test 3: Récupération d'emails
    console.log('\n📧 Test 3: Récupération des derniers emails');
    const emailsTest = await makeRequest('/tools/list_emails', 'POST', {
        folder: 'inbox',
        top: 3
    });
    
    if (emailsTest.success && emailsTest.data.result) {
        const emails = emailsTest.data.result.content[0].json.items;
        console.log(`✅ ${emails.length} emails récupérés:`);
        emails.forEach((email, i) => {
            console.log(`   ${i+1}. De: ${email.sender}`);
            console.log(`      Objet: ${email.subject.slice(0, 60)}...`);
            console.log(`      Reçu: ${email.receivedTime}`);
        });
        passed++;
    } else {
        console.log('❌ Impossible de récupérer les emails');
        console.log('   Error:', emailsTest.data?.error || emailsTest.error);
        failed++;
    }
    
    // Test 4: Test de recherche d'emails
    console.log('\n🔍 Test 4: Recherche d\'emails (avec filtre)');
    const searchTest = await makeRequest('/tools/list_emails', 'POST', {
        folder: 'inbox',
        top: 5,
        query: 'Google'
    });
    
    if (searchTest.success && searchTest.data.result) {
        const emails = searchTest.data.result.content[0].json.items;
        console.log(`✅ ${emails.length} emails trouvés avec le filtre "Google"`);
        emails.forEach((email, i) => {
            console.log(`   ${i+1}. ${email.subject.slice(0, 50)}...`);
        });
        passed++;
    } else {
        console.log('❌ Erreur lors de la recherche d\'emails');
        failed++;
    }
    
    // Test 5: Test des emails envoyés
    console.log('\n📤 Test 5: Récupération des emails envoyés');
    const sentTest = await makeRequest('/tools/list_emails', 'POST', {
        folder: 'sent',
        top: 2
    });
    
    if (sentTest.success && sentTest.data.result) {
        const emails = sentTest.data.result.content[0].json.items;
        console.log(`✅ ${emails.length} emails envoyés récupérés`);
        passed++;
    } else {
        console.log('❌ Erreur lors de la récupération des emails envoyés');
        failed++;
    }
    
    // Résumé
    console.log('\n📋 Résumé des tests:');
    console.log(`✅ Tests réussis: ${passed}`);
    console.log(`❌ Tests échoués: ${failed}`);
    console.log(`📊 Taux de réussite: ${Math.round((passed / (passed + failed)) * 100)}%`);
    
    if (failed === 0) {
        console.log('\n🎉 Tous les tests sont passés ! Le système MCP Outlook fonctionne parfaitement.');
    } else {
        console.log(`\n⚠️  ${failed} test(s) ont échoué. Vérifiez les logs ci-dessus.`);
    }
    
    return failed === 0;
}

// Exécuter les tests si appelé directement
if (import.meta.url === `file://${process.argv[1]}`) {
    runTests().then(success => {
        process.exit(success ? 0 : 1);
    }).catch(error => {
        console.error('💥 Erreur fatale:', error);
        process.exit(1);
    });
}

export { runTests };