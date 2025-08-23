/**
 * MCP Outlook Local Server (Windows-only, no Azure App Registration)
 *
 * This server exposes local Outlook (COM) capabilities to Claude Code via MCP over stdio.
 * It DOES NOT use Microsoft Graph or any Azure App Registration.
 *
 * Requirements (create a project folder and run):
 *   1) Node.js 18+
 *   2) npm init -y
 *   3) npm install @modelcontextprotocol/sdk winax
 *   4) Add to package.json: { "type": "module" }
 *   5) Save this file as mcp-outlook-local.js
 *
 * Configure Claude Desktop/Claude Code (settings > Tools > MCP):
 *   {
 *     "mcpServers": {
 *       "outlook-local": {
 *         "command": "node",
 *         "args": ["/ABSOLUTE/PATH/TO/mcp-outlook-local.js"],
 *         "env": {}
 *       }
 *     }
 *   }
 *
 * Exposed tools:
 *   - list_emails({ folder = "inbox"|"sent"|"drafts", top = 20, query? })
 *   - send_email({ to, subject, body, html = false, cc?, bcc?, attachments? = [] })
 *   - list_events({ start, end, top = 50 })  // ISO dates
 *   - create_event({ subject, start, end, location?, body?, requiredAttendees? = [] })
 *
 * Security:
 *   - Runs locally. Uses your already-authenticated Outlook profile via COM.
 *   - No external network calls. No tokens stored.
 *
 * Notes:
 *   - Windows-only (COM automation via winax).
 *   - Outlook must be installed and logged-in.
 */

import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { CallToolRequestSchema, ListToolsRequestSchema } from "@modelcontextprotocol/sdk/types.js";
import * as fs from "fs";

// Variables globales
let winax;
let server;

// Outlook Default Folder IDs
const FOLDERS = {
  inbox: 6,
  sent: 5,
  drafts: 16,
  calendar: 9,
};

function getOutlookNamespace() {
  try {
    const outlookApp = new winax.Object("Outlook.Application");
    const mapi = outlookApp.GetNamespace("MAPI");
    return { outlookApp, mapi };
  } catch (err) {
    throw new Error(
      "Unable to access Outlook via COM. Ensure Outlook is installed and you have a configured profile.\n" +
        String(err)
    );
  }
}

function toStringSafe(v) {
  if (v === null || v === undefined) return "";
  return String(v);
}

function buildDateFilter(startISO, endISO, fieldName = "[Start]") {
  return { start: new Date(startISO), end: new Date(endISO) };
}

(async () => {
  try {
    console.error("[MCP Outlook] Démarrage du serveur MCP...");

    // Lazy import pour winax
    try {
      const winaxModule = await import("winax");
      winax = winaxModule.default || winaxModule;
    } catch (e) {
      console.error(
        "[MCP Outlook] Missing dependency 'winax' ou plateforme non supportée. Run: npm install winax (Windows only)."
      );
      process.exit(1);
    }

    // Test COM rapide
    const outlookTest = new winax.Object("Outlook.Application");
    console.error("[MCP Outlook] COM Outlook accessible !");

    // Création du serveur MCP
    server = new Server(
      { name: "outlook-local", version: "0.1.0" },
      { capabilities: { tools: {} } }
    );

    // Handler pour lister les outils
    server.setRequestHandler(ListToolsRequestSchema, async () => {
      return {
        tools: [
          {
            name: "list_emails",
            description: "List emails from a local Outlook folder. Supports inbox/sent/drafts. Returns basic fields.",
            inputSchema: {
              type: "object",
              properties: {
                folder: {
                  type: "string",
                  enum: ["inbox", "sent", "drafts"],
                  default: "inbox",
                },
                top: { type: "number", minimum: 1, maximum: 200, default: 20 },
                query: {
                  type: "string",
                  description: "Optional substring filter applied to Subject or SenderName (case-insensitive)",
                },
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
                draft: {
                  type: "boolean",
                  description: "If true, save to Drafts instead of sending",
                  default: false,
                },
              },
              required: ["to", "subject"],
            },
          },
          {
            name: "list_events",
            description: "List calendar events in a date range from local Outlook.",
            inputSchema: {
              type: "object",
              properties: {
                start: { type: "string", description: "ISO date/time" },
                end: { type: "string", description: "ISO date/time" },
                top: { type: "number", minimum: 1, maximum: 500, default: 50 },
              },
              required: ["start", "end"],
            },
          },
          {
            name: "create_event",
            description: "Create a calendar event/meeting in local Outlook. Use ISO datetimes.",
            inputSchema: {
              type: "object",
              properties: {
                subject: { type: "string" },
                start: { type: "string", description: "ISO date/time" },
                end: { type: "string", description: "ISO date/time" },
                location: { type: "string" },
                body: { type: "string" },
                requiredAttendees: {
                  type: "array",
                  items: { type: "string" },
                  description: "Email addresses",
                  default: [],
                },
                asMeeting: {
                  type: "boolean",
                  description: "If true, marks as a meeting with attendees",
                  default: true,
                },
              },
              required: ["subject", "start", "end"],
            },
          },
        ],
      };
    });

    // Handler pour appeler un outil
    server.setRequestHandler(CallToolRequestSchema, async (request) => {
      const { name, arguments: args } = request.params;
      
      if (name === "list_emails") {
        const { folder = "inbox", top = 20, query } = args;
        const { mapi } = getOutlookNamespace();
        const fId = FOLDERS[folder] ?? FOLDERS.inbox;
        const olFolder = mapi.GetDefaultFolder(fId);
        const items = olFolder.Items;

        // Sort by ReceivedTime desc if available
        try {
          items.Sort("[ReceivedTime]", true);
        } catch (_) {}

        const max = Math.min(Number(top) || 20, 200);
        const q = query ? String(query).toLowerCase() : null;
        const results = [];

        // Items is 1-based in COM; iterate from 1..count
        const count = items.Count;
        for (let i = count; i >= Math.max(1, count - max * 5); i--) {
          if (results.length >= max) break;
          try {
            const mail = items.Item(i);
            // Filter by MessageClass to avoid meeting items here
            const cls = toStringSafe(mail.MessageClass);
            if (!cls.startsWith("IPM.Note")) continue;

            const subject = toStringSafe(mail.Subject);
            const sender = toStringSafe(mail.SenderName || mail.Sender?.Name);
            const fromAddr = toStringSafe(mail.SenderEmailAddress || mail.Sender?.Address);
            const received = toStringSafe(mail.ReceivedTime);

            if (q) {
              const hay = (subject + "\n" + sender + "\n" + fromAddr).toLowerCase();
              if (!hay.includes(q)) continue;
            }

            results.push({
              subject,
              sender,
              from: fromAddr,
              receivedTime: received,
              to: toStringSafe(mail.To),
              cc: toStringSafe(mail.CC),
              hasAttachments: Boolean(mail.Attachments?.Count > 0),
              entryId: toStringSafe(mail.EntryID),
              bodyPreview: toStringSafe(mail.Body).slice(0, 280),
            });
          } catch (_) {
            // skip any problematic items
          }
        }

        return {
          content: [
            {
              type: "json",
              json: { folder, count: results.length, items: results },
            },
          ],
        };
      }
      
      if (name === "send_email") {
        const { to, cc, bcc, subject, body = "", html = false, attachments = [], draft = false } = args;
        const { outlookApp } = getOutlookNamespace();
        const mail = outlookApp.CreateItem(0); // olMailItem

        if (to) mail.To = to;
        if (cc) mail.CC = cc;
        if (bcc) mail.BCC = bcc;
        mail.Subject = subject ?? "";
        if (html) mail.HTMLBody = body ?? "";
        else mail.Body = body ?? "";

        if (attachments && Array.isArray(attachments)) {
          for (const p of attachments) {
            try {
              if (p && fs.existsSync(p)) mail.Attachments.Add(p);
            } catch (_) {}
          }
        }

        if (draft) {
          mail.Save();
          return { content: [{ type: "text", text: "Draft saved in Outlook." }] };
        } else {
          mail.Send();
          return { content: [{ type: "text", text: "Email sent via Outlook." }] };
        }
      }
      
      if (name === "list_events") {
        const { start, end, top = 50 } = args;
        const { mapi } = getOutlookNamespace();
        const cal = mapi.GetDefaultFolder(FOLDERS.calendar);
        const items = cal.Items;

        // Important: For calendar, include recurrences and sort by start
        try {
          items.IncludeRecurrences = true;
          items.Sort("[Start]");
        } catch (_) {}

        const { start: s, end: e } = buildDateFilter(start, end, "[Start]");
        const max = Math.min(Number(top) || 50, 500);

        const results = [];
        const count = items.Count;
        for (let i = 1; i <= count; i++) {
          if (results.length >= max) break;
          try {
            const it = items.Item(i);
            const cls = toStringSafe(it.MessageClass);
            if (!cls.startsWith("IPM.Appointment")) continue;

            const st = new Date(toStringSafe(it.Start));
            const en = new Date(toStringSafe(it.End));
            if (isNaN(st) || isNaN(en)) continue;
            if (st < s || st > e) continue;

            results.push({
              subject: toStringSafe(it.Subject),
              start: st.toISOString(),
              end: en.toISOString(),
              location: toStringSafe(it.Location),
              organizer: toStringSafe(it.Organizer),
              requiredAttendees: toStringSafe(it.RequiredAttendees),
              entryId: toStringSafe(it.EntryID),
            });
          } catch (_) {}
        }

        return {
          content: [
            {
              type: "json",
              json: { start, end, count: results.length, items: results },
            },
          ],
        };
      }
      
      if (name === "create_event") {
        const { subject, start, end, location = "", body = "", requiredAttendees = [], asMeeting = true } = args;
        const { outlookApp } = getOutlookNamespace();
        const appt = outlookApp.CreateItem(1); // olAppointmentItem

        appt.Subject = subject;
        appt.Start = new Date(start);
        appt.End = new Date(end);
        appt.Location = location;
        appt.Body = body;

        if (asMeeting && requiredAttendees && requiredAttendees.length > 0) {
          for (const addr of requiredAttendees) {
            try {
              const rec = appt.Recipients.Add(addr);
              rec.Type = 1; // Required
            } catch (_) {}
          }
          appt.MeetingStatus = 1; // olMeeting
        }

        appt.Save();
        if (asMeeting && requiredAttendees.length > 0) {
          appt.Send();
          return { content: [{ type: "text", text: "Meeting created and invitations sent." }] };
        } else {
          return { content: [{ type: "text", text: "Appointment created in calendar." }] };
        }
      }
      
      throw new Error(`Unknown tool: ${name}`);
    });

    // Start MCP over stdio
    const transport = new StdioServerTransport();
    await server.connect(transport);

    console.error("[MCP Outlook] Server is running over stdio (local, COM-based). Ready.");

  } catch (err) {
    console.error("[MCP Outlook] ERREUR:", err);
  }
})();
