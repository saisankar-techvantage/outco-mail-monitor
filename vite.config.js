import react from "@vitejs/plugin-react";
import { defineConfig, loadEnv } from "vite";

function mailWorkflowApiPlugin() {
  let config;

  return {
    name: "mail-workflow-api",
    configResolved(resolvedConfig) {
      const env = loadEnv(resolvedConfig.mode, resolvedConfig.root, "");
      const workflowBaseUrl = env.WORKFLOW_BASE_URL || env.VITE_WORKFLOW_BASE_URL || "";
      const workflowRunPath =
        env.WORKFLOW_RUN_PATH || env.VITE_WORKFLOW_RUN_PATH || "/api/workflows/f3a5cafb-b9dc-4216-adcc-a0c0694a3dd6/run";
      const workflowStatusPath = env.WORKFLOW_STATUS_PATH || env.VITE_WORKFLOW_STATUS_PATH || "/api/workflows/status";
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
        workflowRunUrl:
          env.WORKFLOW_RUN_URL ||
          env.VITE_WORKFLOW_RUN_URL ||
          buildUrl(workflowBaseUrl, workflowRunPath) ||
          "https://dev-v2.zentis.ai/api/workflows/f3a5cafb-b9dc-4216-adcc-a0c0694a3dd6/run",
        workflowStatusUrl:
          env.WORKFLOW_STATUS_URL ||
          env.VITE_WORKFLOW_STATUS_URL ||
          buildUrl(workflowBaseUrl, workflowStatusPath) ||
          "https://dev-v2.zentis.ai/api/workflows/status",
        workflowToken: env.WORKFLOW_TOKEN || env.VITE_WORKFLOW_TOKEN || "",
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

      if (req.method === "POST" && req.url.startsWith("/api/workflow/run")) {
        const body = await readJsonBody(req);
        await handleWorkflowRun(res, getConfig(), body.mail);
        return;
      }

      if (req.method === "GET" && req.url.startsWith("/api/workflow/status")) {
        const url = new URL(req.url, "http://localhost");
        await handleWorkflowStatus(res, getConfig(), url.searchParams.get("run_ids") || "");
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

async function handleWorkflowRun(res, config, mail) {
  validateConfig(config, ["workflowRunUrl"]);

  if (!mail) {
    sendJson(res, 400, { message: "Missing mail payload." });
    return;
  }

  const headers = { "Content-Type": "application/json" };
  if (config.workflowToken) {
    headers.Authorization = `Bearer ${config.workflowToken}`;
  }

  const response = await fetch(config.workflowRunUrl, {
    method: "POST",
    headers,
    body: JSON.stringify(buildWorkflowPayload(mail)),
  });
  await forwardJsonResponse(res, response, "Workflow run request failed");
}

async function handleWorkflowStatus(res, config, runIds) {
  validateConfig(config, ["workflowStatusUrl"]);

  if (!runIds) {
    sendJson(res, 400, { message: "Missing run_ids query parameter." });
    return;
  }

  const headers = {};
  if (config.workflowToken) {
    headers.Authorization = `Bearer ${config.workflowToken}`;
  }

  const response = await fetch(`${config.workflowStatusUrl}?run_ids=${encodeURIComponent(runIds)}`, {
    headers,
  });
  await forwardJsonResponse(res, response, "Workflow status request failed");
}

function buildWorkflowPayload(mail) {
  return {
    batch_config: {
      source_type: "manual",
      base_url: "",
      endpoint: "",
      query: "",
      response_path: "results",
      database: "",
      collection: "",
      mongo_filter: "",
      record_limit: 0,
      headers: [],
      manual_data: mail,
    },
    input_data: null,
  };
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

function readJsonBody(req) {
  return new Promise((resolve, reject) => {
    let body = "";
    req.on("data", (chunk) => {
      body += chunk;
    });
    req.on("end", () => {
      if (!body) {
        resolve({});
        return;
      }

      try {
        resolve(JSON.parse(body));
      } catch (error) {
        reject(Object.assign(new Error("Request body must be valid JSON."), { statusCode: 400 }));
      }
    });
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
});
