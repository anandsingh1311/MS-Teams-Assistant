import http from "node:http";
import { readFile } from "node:fs/promises";
import { extname, join, normalize } from "node:path";
import { fileURLToPath } from "node:url";

const PORT = Number(process.env.PORT || 3000);
const HOST = process.env.HOST || "127.0.0.1";
const ROOT = fileURLToPath(new URL(".", import.meta.url));
const PUBLIC_DIR = join(ROOT, "public");
const OPENAI_BASE_URL = "https://api.openai.com/v1";
const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";

const mimeTypes = {
  ".html": "text/html; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".svg": "image/svg+xml",
  ".ico": "image/x-icon"
};

function sendJson(res, status, payload) {
  res.writeHead(status, {
    "content-type": "application/json; charset=utf-8",
    "cache-control": "no-store"
  });
  res.end(JSON.stringify(payload));
}

function sendError(res, status, message, details) {
  sendJson(res, status, { error: message, details });
}

async function readJson(req) {
  let raw = "";
  for await (const chunk of req) {
    raw += chunk;
    if (raw.length > 5_000_000) {
      throw new Error("Request body is too large.");
    }
  }
  return raw ? JSON.parse(raw) : {};
}

function getOpenAIKey(req, body = {}) {
  const headerKey = req.headers["x-openai-api-key"];
  return String(headerKey || body.openaiApiKey || process.env.OPENAI_API_KEY || "").trim();
}

function stripHtml(value = "") {
  return String(value)
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/p>/gi, "\n")
    .replace(/<[^>]*>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function compactText(value, maxLength) {
  const text = String(value || "").replace(/\s+/g, " ").trim();
  if (text.length <= maxLength) return text;
  return `${text.slice(0, maxLength - 3)}...`;
}

async function graphFetch(path, token) {
  const response = await fetch(`${GRAPH_BASE_URL}${path}`, {
    headers: {
      authorization: `Bearer ${token}`,
      accept: "application/json"
    }
  });

  const text = await response.text();
  const payload = text ? JSON.parse(text) : {};

  if (!response.ok) {
    const graphMessage = payload?.error?.message || response.statusText;
    throw new Error(`Microsoft Graph ${response.status}: ${graphMessage}`);
  }

  return payload;
}

async function openAIFetch(path, apiKey, payload) {
  const response = await fetch(`${OPENAI_BASE_URL}${path}`, {
    method: payload ? "POST" : "GET",
    headers: {
      authorization: `Bearer ${apiKey}`,
      "content-type": "application/json"
    },
    body: payload ? JSON.stringify(payload) : undefined
  });

  const text = await response.text();
  const data = text ? JSON.parse(text) : {};

  if (!response.ok) {
    const openAIMessage = data?.error?.message || response.statusText;
    throw new Error(`OpenAI ${response.status}: ${openAIMessage}`);
  }

  return data;
}

function extractResponseText(payload) {
  if (typeof payload.output_text === "string") return payload.output_text;

  const chunks = [];
  for (const item of payload.output || []) {
    for (const content of item.content || []) {
      if (content.type === "output_text" && content.text) chunks.push(content.text);
      if (content.type === "text" && content.text) chunks.push(content.text);
    }
  }
  return chunks.join("\n").trim();
}

function buildTeamsContext({ user, chats }) {
  const lines = [
    `Current user: ${user?.displayName || user?.mail || user?.userPrincipalName || "Unknown"}`
  ];

  for (const chat of chats || []) {
    lines.push("");
    lines.push(`Chat: ${chat.title || chat.topic || chat.id} (${chat.chatType || "chat"})`);
    lines.push(`Last updated: ${chat.lastUpdatedDateTime || "unknown"}`);
    for (const message of chat.messages || []) {
      lines.push(
        `- [${message.createdDateTime || "unknown"}] ${message.sender}: ${compactText(
          message.text,
          900
        )}`
      );
    }
  }

  return lines.join("\n").slice(0, 140_000);
}

async function handleModels(req, res) {
  const body = req.method === "POST" ? await readJson(req) : {};
  const apiKey = getOpenAIKey(req, body);

  if (!apiKey) {
    sendJson(res, 200, {
      models: [
        "gpt-4.1",
        "gpt-4.1-mini",
        "gpt-4o",
        "gpt-4o-mini",
        "o4-mini"
      ],
      source: "fallback"
    });
    return;
  }

  const payload = await openAIFetch("/models", apiKey);
  const models = (payload.data || [])
    .map((model) => model.id)
    .filter((id) => /^(gpt|o[0-9]|chatgpt)/i.test(id))
    .sort((a, b) => a.localeCompare(b));

  sendJson(res, 200, { models, source: "openai" });
}

async function handleTeamsSync(req, res) {
  const body = await readJson(req);
  const token = String(body.teamsAccessToken || "").trim();
  const chatLimit = Math.min(Math.max(Number(body.chatLimit || 15), 1), 50);
  const messagesPerChat = Math.min(Math.max(Number(body.messagesPerChat || 25), 5), 50);

  if (!token) {
    sendError(res, 400, "Paste a Microsoft Teams/Microsoft Graph access token first.");
    return;
  }

  const user = await graphFetch("/me?$select=id,displayName,mail,userPrincipalName", token);
  const chatPayload = await graphFetch(
    `/me/chats?$top=${chatLimit}&$orderby=lastUpdatedDateTime desc`,
    token
  );

  const chats = [];
  for (const chat of chatPayload.value || []) {
    let messages = [];
    try {
      const encodedChatId = encodeURIComponent(chat.id);
      const messagePayload = await graphFetch(
        `/chats/${encodedChatId}/messages?$top=${messagesPerChat}`,
        token
      );

      messages = (messagePayload.value || [])
        .map((message) => ({
          id: message.id,
          createdDateTime: message.createdDateTime,
          sender:
            message.from?.user?.displayName ||
            message.from?.application?.displayName ||
            message.from?.device?.displayName ||
            "Unknown",
          text: stripHtml(message.body?.content || ""),
          importance: message.importance,
          webUrl: message.webUrl
        }))
        .filter((message) => message.text)
        .reverse();
    } catch (error) {
      messages = [
        {
          id: "sync-error",
          createdDateTime: new Date().toISOString(),
          sender: "Sync notice",
          text: error.message
        }
      ];
    }

    chats.push({
      id: chat.id,
      title: chat.topic || chat.chatType || "Teams chat",
      topic: chat.topic,
      chatType: chat.chatType,
      lastUpdatedDateTime: chat.lastUpdatedDateTime,
      messages
    });
  }

  sendJson(res, 200, {
    user,
    chats,
    syncedAt: new Date().toISOString(),
    context: buildTeamsContext({ user, chats })
  });
}

async function handleAnalyze(req, res) {
  const body = await readJson(req);
  const apiKey = getOpenAIKey(req, body);
  const model = String(body.model || "gpt-4.1-mini").trim();
  const context = String(body.context || "");

  if (!apiKey) {
    sendError(res, 400, "Provide an OpenAI API key in the UI or set OPENAI_API_KEY.");
    return;
  }
  if (!context) {
    sendError(res, 400, "Sync Microsoft Teams chats before asking for analysis.");
    return;
  }

  const payload = await openAIFetch("/responses", apiKey, {
    model,
    instructions:
      "You analyze Microsoft Teams chat transcripts for the current user. Return concise, practical JSON only.",
    input: [
      {
        role: "user",
        content: [
          {
            type: "input_text",
            text:
              "Summarize the chat context and identify items pending on the current user. " +
              "Use this exact JSON shape: {\"summary\":\"...\",\"pending\":[{\"title\":\"...\",\"owner\":\"me\",\"source\":\"...\",\"due\":\"\",\"status\":\"pending\",\"evidence\":\"...\"}],\"followUps\":[\"...\"]}. " +
              "Only include pending items that appear to require action from the current user. If unsure, mention uncertainty in evidence.\n\n" +
              context
          }
        ]
      }
    ],
    text: {
      format: {
        type: "json_schema",
        name: "teams_pending_analysis",
        strict: true,
        schema: {
          type: "object",
          additionalProperties: false,
          properties: {
            summary: { type: "string" },
            pending: {
              type: "array",
              items: {
                type: "object",
                additionalProperties: false,
                properties: {
                  title: { type: "string" },
                  owner: { type: "string" },
                  source: { type: "string" },
                  due: { type: "string" },
                  status: { type: "string" },
                  evidence: { type: "string" }
                },
                required: ["title", "owner", "source", "due", "status", "evidence"]
              }
            },
            followUps: {
              type: "array",
              items: { type: "string" }
            }
          },
          required: ["summary", "pending", "followUps"]
        }
      }
    }
  });

  const text = extractResponseText(payload);
  let analysis;
  try {
    analysis = JSON.parse(text);
  } catch {
    analysis = { summary: text, pending: [], followUps: [] };
  }

  sendJson(res, 200, { analysis, raw: text });
}

async function handleAgent(req, res) {
  const body = await readJson(req);
  const apiKey = getOpenAIKey(req, body);
  const model = String(body.model || "gpt-4.1-mini").trim();
  const context = String(body.context || "");
  const analysis = body.analysis || {};
  const messages = Array.isArray(body.messages) ? body.messages.slice(-12) : [];

  if (!apiKey) {
    sendError(res, 400, "Provide an OpenAI API key in the UI or set OPENAI_API_KEY.");
    return;
  }

  const conversation = messages
    .map((message) => `${message.role === "assistant" ? "Agent" : "User"}: ${message.content}`)
    .join("\n\n");

  const payload = await openAIFetch("/responses", apiKey, {
    model,
    instructions:
      "You are a private work assistant for Microsoft Teams. Be direct, concise, and action-oriented. " +
      "Use the Teams context and pending-items analysis when relevant. If the user asks for something unsupported by the context, say what you need.",
    input: [
      {
        role: "user",
        content: [
          {
            type: "input_text",
            text:
              `Teams context:\n${context || "No Teams context has been synced yet."}\n\n` +
              `Known analysis:\n${JSON.stringify(analysis, null, 2)}\n\n` +
              `Conversation:\n${conversation}`
          }
        ]
      }
    ]
  });

  sendJson(res, 200, { reply: extractResponseText(payload) });
}

async function serveStatic(req, res) {
  const requestUrl = new URL(req.url, `http://${req.headers.host}`);
  const pathname = requestUrl.pathname === "/" ? "/index.html" : requestUrl.pathname;
  const safePath = normalize(decodeURIComponent(pathname)).replace(/^(\.\.[/\\])+/, "");
  const filePath = join(PUBLIC_DIR, safePath);

  if (!filePath.startsWith(PUBLIC_DIR)) {
    sendError(res, 403, "Forbidden");
    return;
  }

  try {
    const body = await readFile(filePath);
    res.writeHead(200, {
      "content-type": mimeTypes[extname(filePath)] || "application/octet-stream",
      "cache-control": "no-store"
    });
    res.end(body);
  } catch {
    sendError(res, 404, "Not found");
  }
}

const server = http.createServer(async (req, res) => {
  try {
    const { pathname } = new URL(req.url, `http://${req.headers.host}`);

    if (pathname === "/api/models" && (req.method === "GET" || req.method === "POST")) {
      await handleModels(req, res);
      return;
    }
    if (pathname === "/api/teams/sync" && req.method === "POST") {
      await handleTeamsSync(req, res);
      return;
    }
    if (pathname === "/api/analyze" && req.method === "POST") {
      await handleAnalyze(req, res);
      return;
    }
    if (pathname === "/api/agent" && req.method === "POST") {
      await handleAgent(req, res);
      return;
    }

    if (req.method === "GET") {
      await serveStatic(req, res);
      return;
    }

    sendError(res, 405, "Method not allowed");
  } catch (error) {
    sendError(res, 500, error.message || "Unexpected server error");
  }
});

server.listen(PORT, HOST, () => {
  console.log(`Teams action agent running at http://${HOST}:${PORT}`);
});
