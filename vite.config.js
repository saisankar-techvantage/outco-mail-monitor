import react from "@vitejs/plugin-react";
import { defineConfig, loadEnv } from "vite";

function mailWorkflowApiPlugin() {
  let config;

  return {
    name: "mail-workflow-api",
    configResolved(resolvedConfig) {
      const env = loadEnv(resolvedConfig.mode, resolvedConfig.root, "");
      const mailMonitorBaseUrl = env.MAIL_MONITOR_BASE_URL || env.VITE_MAIL_MONITOR_BASE_URL || "";
      const mailUnreadPath = env.MAIL_UNREAD_PATH || env.VITE_MAIL_UNREAD_PATH || "/api/mail/unread";

      config = {
        tenantId: env.MS_TENANT_ID || env.VITE_MS_TENANT_ID || "",
        clientId: env.MS_CLIENT_ID || env.VITE_MS_CLIENT_ID || "",
        clientSecret: env.MS_CLIENT_SECRET || env.VITE_MS_CLIENT_SECRET || "",
        mailboxUser: env.MS_MAILBOX_USER || env.VITE_MS_MAILBOX_USER || "",
        graphScope: env.GRAPH_SCOPE || env.VITE_GRAPH_SCOPE || "https://graph.microsoft.com/.default",
        mailUnreadUrl: env.MAIL_UNREAD_URL || env.VITE_MAIL_UNREAD_URL || buildUrl(mailMonitorBaseUrl, mailUnreadPath),
        mailMonitorToken: env.MAIL_MONITOR_TOKEN || env.VITE_MAIL_MONITOR_TOKEN || "",
        zentisBaseUrl: env.ZENTIS_BASE_URL || env.VITE_ZENTIS_BASE_URL || env.WORKFLOW_BASE_URL || "https://dev-v2.zentis.ai",
        zentisToken: env.ZENTIS_TOKEN || env.VITE_ZENTIS_TOKEN || env.WORKFLOW_TOKEN || env.VITE_WORKFLOW_TOKEN || "",
      };
    },
    configureServer(server) {
      registerApiRoutes(server.middlewares, () => config);
    },
    configurePreviewServer(server) {
      registerApiRoutes(server.middlewares, () => config);
    },
  };
}

function registerApiRoutes(middlewares, getConfig) {
  middlewares.use(async (req, res, next) => {
    if (!req.url?.startsWith("/api/")) {
      next();
      return;
    }

    try {
      if (req.method === "GET" && req.url.startsWith("/api/mail/unread")) {
        await handleUnreadMail(res, getConfig());
        return;
      }

      if (req.url.startsWith("/api/workflows/")) {
        await handleZentisWorkflow(req, res, getConfig());
        return;
      }

      sendJson(res, 404, { message: "API route not found." });
    } catch (error) {
      sendJson(res, error.statusCode || 500, { message: error.message || "Unexpected API error." });
    }
  });
}

async function handleUnreadMail(res, config) {
  if (config.mailUnreadUrl) {
    const headers = {};
    if (config.mailMonitorToken) {
      headers.Authorization = `Bearer ${config.mailMonitorToken}`;
    }

    const response = await fetch(config.mailUnreadUrl, { headers });
    await forwardJsonResponse(res, response, "Mail monitor unread mail request failed");
    return;
  }

  validateConfig(config, ["tenantId", "clientId", "clientSecret", "mailboxUser"]);
  const token = await getGraphToken(config);
  const query = new URLSearchParams({
    "$filter": "isRead eq false",
    "$top": "25",
    "$select":
      "id,receivedDateTime,subject,bodyPreview,body,from,toRecipients,ccRecipients,importance,conversationId,internetMessageId",
  });
  const endpoint = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(
    config.mailboxUser,
  )}/mailFolders/inbox/messages?${query.toString()}`;
  const response = await fetch(endpoint, {
    headers: { Authorization: `Bearer ${token}` },
  });
  await forwardJsonResponse(res, response, "Microsoft Graph unread mail request failed");
}

async function getGraphToken(config) {
  const body = new URLSearchParams();
  body.set("client_id", config.clientId);
  body.set("client_secret", config.clientSecret);
  body.set("scope", config.graphScope);
  body.set("grant_type", "client_credentials");

  const response = await fetch(`https://login.microsoftonline.com/${config.tenantId}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body,
  });

  if (!response.ok) {
    throw await createUpstreamError(response, "Microsoft token request failed");
  }

  const data = await response.json();
  return data.access_token;
}

async function handleZentisWorkflow(req, res, config) {
  validateConfig(config, ["zentisBaseUrl"]);

  if (!["GET", "POST"].includes(req.method)) {
    sendJson(res, 405, { message: "Method not allowed." });
    return;
  }

  const url = new URL(req.url, "http://localhost");
  const headers = {};
  if (req.headers["content-type"]) {
    headers["Content-Type"] = req.headers["content-type"];
  }
  if (config.zentisToken) {
    headers.Authorization = `Bearer ${config.zentisToken}`;
  }

  const response = await fetch(`${config.zentisBaseUrl}${url.pathname}${url.search}`, {
    method: req.method,
    headers,
    body: req.method === "POST" ? await readRequestBody(req) : undefined,
  });
  await forwardJsonResponse(res, response, "Zentis workflow request failed");
}

function validateConfig(config, keys) {
  const missing = keys.filter((key) => !config[key]);
  if (missing.length) {
    const error = new Error(`Missing server environment values: ${missing.join(", ")}`);
    error.statusCode = 500;
    throw error;
  }
}

async function forwardJsonResponse(res, response, fallbackMessage) {
  const text = await response.text();
  const contentType = response.headers.get("content-type") || "application/json";

  res.statusCode = response.status;
  res.setHeader("Content-Type", contentType);

  if (response.ok) {
    res.end(text);
    return;
  }

  sendJson(res, response.status, { message: getUpstreamMessage(text, fallbackMessage, response.status) });
}

async function createUpstreamError(response, fallbackMessage) {
  const text = await response.text();
  const error = new Error(getUpstreamMessage(text, fallbackMessage, response.status));
  error.statusCode = response.status;
  return error;
}

function getUpstreamMessage(text, fallbackMessage, status) {
  if (!text) return `${fallbackMessage}: ${status}`;

  try {
    const data = JSON.parse(text);
    return `${fallbackMessage}: ${status} - ${data.error?.message || data.message || data.detail || text}`;
  } catch {
    return `${fallbackMessage}: ${status} - ${text}`;
  }
}

function readRequestBody(req) {
  return new Promise((resolve, reject) => {
    let body = "";
    req.on("data", (chunk) => {
      body += chunk;
    });
    req.on("end", () => resolve(body));
    req.on("error", reject);
  });
}

function sendJson(res, statusCode, data) {
  res.statusCode = statusCode;
  res.setHeader("Content-Type", "application/json");
  res.end(JSON.stringify(data));
}

function buildUrl(baseUrl, path) {
  if (!baseUrl) return "";
  if (!path) return baseUrl;
  return `${baseUrl.replace(/\/+$/, "")}/${path.replace(/^\/+/, "")}`;
}

export default defineConfig({
  plugins: [react(), mailWorkflowApiPlugin()],

  server: {
    host: "0.0.0.0",
    allowedHosts: [
      "unenergetically-civilisatory-arline.ngrok-free.dev",
      "localhost",
      "127.0.0.1",
      ".ngrok-free.app", // Allow all ngrok free domains
      ".ngrok.app",      // Allow paid ngrok domains
    ],
  },

  preview: {
    host: "0.0.0.0",
    allowedHosts: [
      "unenergetically-civilisatory-arline.ngrok-free.dev",
      "localhost",
      "127.0.0.1",
      ".ngrok-free.app",
      ".ngrok.app",
    ],
  },
});
