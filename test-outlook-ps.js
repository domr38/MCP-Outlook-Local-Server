#!/usr/bin/env node

/**
 * Test direct de la couche PowerShell COM — sans MCP, sans bridge HTTP.
 * À lancer sur Windows, Outlook ouvert :  node test-outlook-ps.js
 *
 * Lecture seule : aucun email n'est envoyé, aucun événement n'est créé.
 */

import { invokeOutlook, OutlookError, setDebug } from "./src/outlook-ps.js";

setDebug(process.argv.includes("--debug"));

let passed = 0;
let failed = 0;

async function check(label, action, params, inspect) {
  process.stdout.write(`\n▶ ${label}\n`);
  const t0 = Date.now();
  try {
    const data = await invokeOutlook(action, params);
    const ms = Date.now() - t0;
    const note = inspect ? inspect(data) : "ok";
    console.log(`  ✅ ${note}  (${ms} ms)`);
    passed++;
    return data;
  } catch (err) {
    const ms = Date.now() - t0;
    if (err instanceof OutlookError) {
      console.log(`  ❌ ${err.code} : ${err.message}  (${ms} ms)`);
      if (err.detail) console.log(`     détail : ${JSON.stringify(err.detail).slice(0, 400)}`);
    } else {
      console.log(`  ❌ ${err.message}  (${ms} ms)`);
    }
    failed++;
    return null;
  }
}

async function expectFailure(label, action, params, expectedCode) {
  process.stdout.write(`
▶ ${label}
`);
  try {
    await invokeOutlook(action, params);
    console.log(`  ❌ l'appel a réussi alors que ${expectedCode} était attendu`);
    failed++;
  } catch (err) {
    if (err instanceof OutlookError && err.code === expectedCode) {
      console.log(`  ✅ rejeté avec ${err.code} (plus de repli silencieux sur le profil par défaut)`);
      passed++;
    } else {
      console.log(`  ❌ code inattendu : ${err.code || err.message} (attendu ${expectedCode})`);
      failed++;
    }
  }
}

async function main() {
  console.log("🧪 Couche Outlook PowerShell COM");
  console.log("=".repeat(60));

  await check("ping — Outlook joignable ?", "ping", {}, (d) => `Outlook ${d.outlookVersion}, PowerShell ${d.psVersion}, store « ${d.defaultStore} »`);

  const accounts = await check(
    "list_accounts",
    "list_accounts",
    {},
    (d) => `${d.count} store(s), ${d.accountCount} compte(s) : ${d.outlookAccounts.map((a) => a.smtpAddress || a.displayName).join(", ") || "—"}`
  );

  await check("list_emails — 3 derniers de la boîte de réception", "list_emails", { folder: "inbox", top: 3 }, (d) => {
    const lines = d.items.map((m, i) => `\n     ${i + 1}. [${m.receivedTime.slice(0, 16)}] ${m.sender} — ${m.subject.slice(0, 50)}`);
    return `${d.count} email(s), ${d.scanned} item(s) parcouru(s)${lines.join("")}`;
  });

  await check("list_emails — non lus (Restrict côté Outlook)", "list_emails", { folder: "inbox", top: 5, unreadOnly: true }, (d) =>
    `${d.count} non lu(s), filtres délégués à Outlook : [${d.filters.appliedByOutlook.join(", ") || "aucun"}]`
  );

  await check("list_emails — recherche textuelle", "list_emails", { folder: "inbox", top: 5, query: "a" }, (d) =>
    `${d.count} résultat(s), ${d.scanned} parcouru(s), délégué : [${d.filters.appliedByOutlook.join(", ") || "aucun"}]`
  );

  await check("list_emails — dossier 'sent'", "list_emails", { folder: "sent", top: 2 }, (d) => `${d.count} email(s) envoyé(s)`);

  const now = new Date();
  const start = new Date(now.getTime() - 7 * 86400_000).toISOString();
  const end = new Date(now.getTime() + 7 * 86400_000).toISOString();
  await check("list_events — ±7 jours", "list_events", { start, end, top: 10 }, (d) => {
    const lines = d.items.slice(0, 5).map((e) => `\n     • ${e.start.slice(0, 16)} → ${e.end.slice(11, 16)}  ${e.subject.slice(0, 45)}`);
    return `${d.count} événement(s), filtre serveur : ${d.serverSideFilter}${lines.join("")}`;
  });

  await check("list_folders", "list_folders", {}, (d) => `${d.totalFolders} dossier(s), ${d.foldersWithUnread.length} avec des non-lus`);

  await check("scan_unread_emails", "scan_unread_emails", { maxResults: 10 }, (d) =>
    `${d.count} non-lu(s) sur ${d.foldersScanned} dossier(s) scanné(s)`
  );

  // Chemin de dossier réel, issu de list_folders
  const folders = await invokeOutlook("list_folders", {}).catch(() => null);
  const mailFolder = folders?.folders?.find((f) => f.defaultItemType === 0 && f.totalItems > 0);
  if (mailFolder) {
    await check(`list_emails_by_path — « ${mailFolder.path} »`, "list_emails_by_path", { folderPath: mailFolder.path, top: 2 }, (d) =>
      `${d.count} email(s)`
    );
  } else {
    console.log("\n▶ list_emails_by_path\n  ⏭  aucun dossier courrier non vide trouvé");
  }

  await expectFailure(
    "profil inexistant → erreur explicite attendue",
    "list_emails",
    { profile: "profil.qui.nexiste.pas@nulle.part", top: 1 },
    "PROFILE_NOT_FOUND"
  );

  console.log("\n" + "=".repeat(60));
  console.log(`✅ réussis : ${passed}   ❌ échoués : ${failed}`);
  process.exit(failed === 0 ? 0 : 1);
}

main().catch((err) => {
  console.error("💥 Erreur fatale :", err);
  process.exit(1);
});
