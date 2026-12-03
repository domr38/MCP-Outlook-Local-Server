/**
 * MCP Outlook Local Server (Windows uniquement, sans Azure App Registration)
 *
 * Expose Outlook (bureau) à Claude Code via MCP sur stdio.
 * Aucun appel à Microsoft Graph, aucun token, aucune dépendance native :
 * chaque opération est déléguée à un processus PowerShell qui pilote COM
 * (voir src/outlook-ps.js et powershell/outlook.ps1).
 *
 * Prérequis :
 *   1) Node.js 18+
 *   2) npm install
 *   3) Outlook (bureau) installé avec un profil configuré
 *
 * Configuration Claude Code / Claude Desktop :
 *   {
 *     "mcpServers": {
 *       "outlook-local": {
 *         "command": "node",
 *         "args": ["C:/CHEMIN/VERS/mcp-outlook-local.js"]
 *       }
 *     }
 *   }
 *
 * Outils exposés :
 *   - list_emails, send_email, list_events, create_event
 *   - list_accounts, list_folders, scan_unread_emails, list_emails_by_path
 *
 * Variables d'environnement :
 *   - OUTLOOK_PS_EXE   : exécutable PowerShell (défaut : powershell.exe)
 *   - OUTLOOK_PS_DEBUG : journal détaillé des appels PowerShell
 */

import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { CallToolRequestSchema, ListToolsRequestSchema } from "@modelcontextprotocol/sdk/types.js";

import { invokeOutlook, OutlookError, setDebug, getScriptPath } from "./src/outlook-ps.js";

const PROFILE_PARAM = {
  type: "string",
  description:
    "Nom du profil Outlook : adresse SMTP d'un compte (ex. 'compte.pro@entreprise.com') ou nom affiché d'un store. Utiliser list_accounts pour les valeurs valides. Omis : profil par défaut.",
};

const TOOLS = [
  {
    name: "list_emails",
    description:
      "List emails from a local Outlook folder. Supports inbox/sent/drafts with filtering options.",
    inputSchema: {
      type: "object",
      properties: {
        folder: { type: "string", enum: ["inbox", "sent", "drafts"], default: "inbox" },
        top: { type: "number", minimum: 1, maximum: 200, default: 20 },
        query: {
          type: "string",
          description: "Optional substring filter applied to Subject or SenderName (case-insensitive)",
        },
        profile: PROFILE_PARAM,
        unreadOnly: { type: "boolean", description: "If true, returns only unread emails", default: false },
        fromSender: { type: "string", description: "Filter emails from specific sender (email address or name)" },
      },
      required: [],
    },
  },
  {
    name: "send_email",
    description: "Send an email using local Outlook. Supports text or HTML body and attachments.",
    inputSchema: {
      type: "object",
      properties: {
        to: { type: "string", description: "Comma/semicolon-separated recipients" },
        cc: { type: "string" },
        bcc: { type: "string" },
        subject: { type: "string" },
        body: { type: "string" },
        html: { type: "boolean", default: false },
        attachments: {
          type: "array",
          items: { type: "string" },
          description: "Absolute file paths to attach",
          default: [],
        },
        draft: { type: "boolean", description: "If true, save to Drafts instead of sending", default: false },
        profile: PROFILE_PARAM,
      },
      required: ["to", "subject"],
    },
  },
  {
    name: "list_events",
    description: "List calendar events in a date range from local Outlook (overlapping events included).",
    inputSchema: {
      type: "object",
      properties: {
        start: { type: "string", description: "ISO date/time" },
        end: { type: "string", description: "ISO date/time" },
        top: { type: "number", minimum: 1, maximum: 500, default: 50 },
        profile: PROFILE_PARAM,
      },
      required: ["start", "end"],
    },
  },
  {
    name: "create_event",
    description: "Create a calendar appointment or meeting in local Outlook.",
    inputSchema: {
      type: "object",
      properties: {
        subject: { type: "string" },
        start: { type: "string", description: "ISO date/time" },
        end: { type: "string", description: "ISO date/time" },
        location: { type: "string" },
        body: { type: "string" },
        requiredAttendees: { type: "array", items: { type: "string" }, default: [] },
        asMeeting: {
          type: "boolean",
          description: "If true and attendees are provided, sends meeting invitations",
          default: true,
        },
        profile: PROFILE_PARAM,
      },
      required: ["subject", "start", "end"],
    },
  },
  {
    name: "list_accounts",
    description:
      "List all configured Outlook stores and accounts. Use it to discover the valid values for the 'profile' parameter.",
    inputSchema: { type: "object", properties: {}, required: [] },
  },
  {
    name: "list_folders",
    description: "List the full Outlook folder tree with item and unread counts.",
    inputSchema: {
      type: "object",
      properties: { profile: PROFILE_PARAM },
      required: [],
    },
  },
  {
    name: "scan_unread_emails",
    description: "Recursively scan every Outlook folder for unread emails.",
    inputSchema: {
      type: "object",
      properties: {
        profile: PROFILE_PARAM,
        maxResults: { type: "number", minimum: 1, maximum: 500, default: 50 },
      },
      required: [],
    },
  },
  {
    name: "list_emails_by_path",
    description:
      "List emails from a specific folder given its full path (e.g. 'user@email.com/Boîte de réception').",
    inputSchema: {
      type: "object",
      properties: {
        folderPath: { type: "string", description: "Full folder path, '/' or '\\' separated" },
        top: { type: "number", minimum: 1, maximum: 200, default: 20 },
        unreadOnly: { type: "boolean", default: false },
        sortOrder: { type: "string", enum: ["newest_first", "oldest_first"], default: "newest_first" },
        profile: PROFILE_PARAM,
      },
      required: ["folderPath"],
    },
  },
];

const TOOL_NAMES = new Set(TOOLS.map((t) => t.name));

function textResult(payload) {
  return { content: [{ type: "text", text: JSON.stringify(payload, null, 2) }] };
}

function errorResult(toolName, err) {
  const payload =
    err instanceof OutlookError
      ? { tool: toolName, error: { code: err.code, message: err.message, detail: err.detail } }
      : { tool: toolName, error: { code: "INTERNAL_ERROR", message: String(err?.message || err) } };

  return { ...textResult(payload), isError: true };
}

const debugMode = process.argv.includes("--debug") || Boolean(process.env.OUTLOOK_PS_DEBUG);

async function main() {
  setDebug(debugMode);

  console.error("[MCP Outlook] Démarrage du serveur MCP (PowerShell COM)...");
  console.error(`[MCP Outlook] Script PowerShell : ${getScriptPath()}`);
  if (debugMode) console.error("[MCP Outlook] Mode DEBUG activé");

  const server = new Server({ name: "outlook-local", version: "0.2.0" }, { capabilities: { tools: {} } });

  server.setRequestHandler(ListToolsRequestSchema, async () => ({ tools: TOOLS }));

  server.setRequestHandler(CallToolRequestSchema, async (request) => {
    const { name, arguments: args = {} } = request.params;

    if (!TOOL_NAMES.has(name)) {
      throw new Error(`Unknown tool: ${name}`);
    }

    try {
      const data = await invokeOutlook(name, args);
      return textResult(data);
    } catch (err) {
      console.error(`[MCP Outlook] ${name} a échoué :`, err?.code || "", err?.message || err);
      return errorResult(name, err);
    }
  });

  const transport = new StdioServerTransport();
  await server.connect(transport);

  console.error("[MCP Outlook] Serveur prêt (stdio, COM via PowerShell).");

  // Vérification non bloquante : le serveur démarre même si Outlook est fermé.
  invokeOutlook("ping", {})
    .then((info) => {
      console.error(
        `[MCP Outlook] Outlook accessible — version ${info.outlookVersion || "?"}, store par défaut « ${info.defaultStore || "?"} », PowerShell ${info.psVersion || "?"}`
      );
    })
    .catch((err) => {
      console.error(
        `[MCP Outlook] Outlook non joignable pour l'instant (${err?.code || "?"} : ${err?.message || err}). Les outils réessaieront à chaque appel.`
      );
    });
}

main().catch((err) => {
  console.error("[MCP Outlook] ERREUR FATALE :", err);
  process.exit(1);
});
