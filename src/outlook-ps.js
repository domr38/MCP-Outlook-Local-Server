/**
 * Couche d'accès à Outlook : un processus PowerShell éphémère par opération.
 *
 * Remplace winax (module natif, recompilation à chaque version de Node).
 * Node ne parle plus COM : il parle JSON.
 *
 * Contrat (voir powershell/outlook.ps1) :
 *   - les paramètres partent en JSON sur stdin (pas d'argument de ligne de
 *     commande : ni limite de 8191 caractères, ni quoting, ni injection)
 *   - la réponse est une ligne JSON { ok, data } ou { ok, error } sur stdout
 *   - stderr est purement du journal
 *
 * Garanties ajoutées ici :
 *   1. sérialisation des appels (COM supporte mal la concurrence)
 *   2. timeout + kill (un appel bloqué ne gèle plus le serveur MCP)
 *   3. erreurs typées par code
 */

import { spawn } from "node:child_process";
import { fileURLToPath } from "node:url";
import path from "node:path";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const SCRIPT_PATH = path.join(HERE, "..", "powershell", "outlook.ps1");

const PS_EXE = process.env.OUTLOOK_PS_EXE || "powershell.exe";

const DEFAULT_TIMEOUT_MS = 30_000;
const TIMEOUTS_MS = {
  // Outlook peut afficher son garde-fou de sécurité sur l'envoi programmatique.
  send_email: 60_000,
  create_event: 60_000,
  // Parcours complet de l'arborescence : mesure a 50 s sur une boite de
  // 735 dossiers, d'ou une marge large.
  scan_unread_emails: 180_000,
  list_folders: 180_000,
  ping: 20_000,
};

let debugEnabled = Boolean(process.env.OUTLOOK_PS_DEBUG);

export function setDebug(enabled) {
  debugEnabled = Boolean(enabled);
}

export class OutlookError extends Error {
  constructor(code, message, detail = null) {
    super(message);
    this.name = "OutlookError";
    this.code = code;
    this.detail = detail;
  }

  toPayload() {
    return { error: { code: this.code, message: this.message, detail: this.detail } };
  }
}

function log(...args) {
  if (debugEnabled) console.error("[outlook-ps]", ...args);
}

function runPowerShell(action, params, timeoutMs) {
  return new Promise((resolve, reject) => {
    const args = [
      "-NoProfile",
      "-NonInteractive",
      "-ExecutionPolicy",
      "Bypass",
      "-File",
      SCRIPT_PATH,
      "-Action",
      action,
    ];

    log(`→ ${action} (timeout ${timeoutMs}ms)`);
    const started = Date.now();

    let child;
    try {
      child = spawn(PS_EXE, args, { windowsHide: true, stdio: ["pipe", "pipe", "pipe"] });
    } catch (err) {
      reject(new OutlookError("PS_NOT_FOUND", `Impossible de lancer '${PS_EXE}'.`, err.message));
      return;
    }

    const stdoutChunks = [];
    const stderrChunks = [];
    let settled = false;

    const finish = (fn, value) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      fn(value);
    };

    const timer = setTimeout(() => {
      log(`⏱ ${action} dépasse ${timeoutMs}ms, arrêt du processus`);
      try {
        child.kill();
      } catch {}
      finish(
        reject,
        new OutlookError(
          "TIMEOUT",
          `L'opération '${action}' a dépassé ${timeoutMs} ms. Outlook attend peut-être une confirmation à l'écran.`,
          null
        )
      );
    }, timeoutMs);

    child.stdout.on("data", (chunk) => stdoutChunks.push(chunk));
    child.stderr.on("data", (chunk) => stderrChunks.push(chunk));

    child.on("error", (err) => {
      const code = err.code === "ENOENT" ? "PS_NOT_FOUND" : "PS_HOST_ERROR";
      finish(reject, new OutlookError(code, `Échec du lancement de PowerShell : ${err.message}`, String(err.code || "")));
    });

    child.on("close", (exitCode) => {
      const stdout = Buffer.concat(stdoutChunks).toString("utf8").trim();
      const stderr = Buffer.concat(stderrChunks).toString("utf8").trim();

      if (stderr) log(`stderr ${action}:\n${stderr}`);
      log(`← ${action} en ${Date.now() - started}ms (exit ${exitCode})`);

      if (!stdout) {
        finish(
          reject,
          new OutlookError(
            "PS_HOST_ERROR",
            `PowerShell n'a rien renvoyé pour '${action}' (exit ${exitCode}).`,
            stderr.slice(0, 2000) || null
          )
        );
        return;
      }

      let parsed;
      try {
        parsed = JSON.parse(stdout);
      } catch (err) {
        finish(
          reject,
          new OutlookError(
            "PS_HOST_ERROR",
            `Réponse PowerShell illisible pour '${action}'.`,
            { parseError: err.message, stdout: stdout.slice(0, 2000), stderr: stderr.slice(0, 2000) }
          )
        );
        return;
      }

      if (parsed && parsed.ok === true) {
        finish(resolve, parsed.data);
        return;
      }

      const error = (parsed && parsed.error) || {};
      finish(
        reject,
        new OutlookError(
          error.code || "COM_ERROR",
          error.message || `Échec de '${action}'.`,
          error.detail ?? null
        )
      );
    });

    // Les paramètres passent par stdin : aucune valeur utilisateur n'atteint
    // la ligne de commande ni le code PowerShell.
    try {
      child.stdin.on("error", () => {});
      child.stdin.write(JSON.stringify(params ?? {}), "utf8");
      child.stdin.end();
    } catch (err) {
      finish(reject, new OutlookError("PS_HOST_ERROR", `Écriture du payload impossible : ${err.message}`));
    }
  });
}

// File d'attente à une place : un seul processus PowerShell à la fois.
// Deux accès COM concurrents sur le même profil produisent des erreurs
// aléatoires côté Outlook.
let queue = Promise.resolve();

export function invokeOutlook(action, params = {}, options = {}) {
  const timeoutMs = options.timeoutMs ?? TIMEOUTS_MS[action] ?? DEFAULT_TIMEOUT_MS;
  const run = () => runPowerShell(action, params, timeoutMs);
  const result = queue.then(run, run);
  queue = result.then(
    () => undefined,
    () => undefined
  );
  return result;
}

export function getScriptPath() {
  return SCRIPT_PATH;
}
