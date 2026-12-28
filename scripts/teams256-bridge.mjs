#!/usr/bin/env node
import * as NodeCrypto from "node:crypto";
import * as NodeFS from "node:fs";
import * as NodeHttp from "node:http";
import * as NodeOS from "node:os";
import * as NodePath from "node:path";

const HOST = "127.0.0.1";
const PORT = Number(process.env.TEAMS256_BRIDGE_PORT || 25680);
const EXPECTED_HOST_HEADER = `${HOST}:${PORT}`;
const DEFAULT_BASE_URL = "https://www.256teams.com";
const SESSION_COOKIE_NAME = "__Host-world256_session";
const SESSION_TOKEN_PATTERN = /^[A-Za-z0-9_-]{43}$/;
const BRIDGE_TOKEN_HEADER = "x-teams256-bridge-token";
const STATE_DIR = process.env.TEAMS256_STATE_DIR || NodePath.join(NodeOS.homedir(), ".t3-256teams");
const SESSION_FILE = NodePath.join(STATE_DIR, "256teams-admin-session.json");
const BRIDGE_TOKEN_FILE = NodePath.join(STATE_DIR, "bridge-token");
const PROXY_PREFIX = "/api/256teams-admin/proxy/";
const PREDICT_PREFIX = "/api/256teams-admin/predict/";
const MAX_BODY_BYTES = 1024 * 1024;
const LOOPBACK_HOSTS = new Set(["127.0.0.1", "localhost", "::1"]);

const ALLOWED_ORIGINS = [
  /^t3code(?:-[a-z]+)?:\/*app$/i,
  /^https?:\/\/(?:127\.0\.0\.1|localhost|\[::1\])(?::\d+)?$/i,
];

const ALLOWED_PROXY_PATTERNS = [
  /^session$/,
  /^overview$/,
  /^push$/,
  /^feedback$/,
  /^feedback\/[0-9a-f-]{36}$/i,
  /^feedback\/[0-9a-f-]{36}\/screenshot$/i,
  /^accounts$/,
  /^accounts\/[0-9a-f-]{36}$/i,
  /^accounts\/[0-9a-f-]{36}\/(?:balances|achievements|membership|moderation|cards|card-loans|predictor)$/i,
  /^achievements$/,
  /^username-rules$/,
  /^history$/,
  /^card-designs\/player-[a-z0-9-]+$/i,
];

const ALLOWED_PREDICT_PATTERNS = [
  /^landing$/,
  /^profile$/,
  /^slates\/fixtures$/,
  /^slates$/,
  /^leagues\/[a-z0-9-]+$/i,
  /^leagues\/[a-z0-9-]+\/monthly-standings$/i,
  /^leagues\/[a-z0-9-]+\/picker-settings$/i,
  /^leagues\/[a-z0-9-]+\/weeks\/\d+\/members\/[a-z0-9-]+\/scores$/i,
  /^leagues\/[a-z0-9-]+\/members\/[a-z0-9-]+$/i,
];

const ALLOWED_PREDICT_DELETE_PATTERN = /^leagues\/[a-z0-9-]+\/members\/[a-z0-9-]+$/i;

function ensureBridgeToken() {
  NodeFS.mkdirSync(STATE_DIR, { recursive: true });
  try {
    const existing = NodeFS.readFileSync(BRIDGE_TOKEN_FILE, "utf8").trim();
    if (/^[A-Za-z0-9_-]{32,128}$/.test(existing)) return existing;
  } catch {}
  const fresh = NodeCrypto.randomBytes(32).toString("base64url");
  NodeFS.writeFileSync(BRIDGE_TOKEN_FILE, `${fresh}\n`, { encoding: "utf8", mode: 0o600 });
  return fresh;
}

const BRIDGE_TOKEN = ensureBridgeToken();
const BRIDGE_TOKEN_BUF = Buffer.from(BRIDGE_TOKEN, "utf8");

function hasValidBridgeToken(headerValue) {
  if (typeof headerValue !== "string" || headerValue.length === 0) return false;
  const candidate = Buffer.from(headerValue.trim(), "utf8");
  if (candidate.length !== BRIDGE_TOKEN_BUF.length) return false;
  return NodeCrypto.timingSafeEqual(candidate, BRIDGE_TOKEN_BUF);
}

function isHostAllowed(hostHeader) {
  return typeof hostHeader === "string" && hostHeader.trim().toLowerCase() === EXPECTED_HOST_HEADER;
}

function isOriginAllowed(originHeader, fetchSiteHeader) {
  if (typeof fetchSiteHeader === "string" && fetchSiteHeader.toLowerCase() === "cross-site") {
    return false;
  }
  if (!originHeader) return true;
  return ALLOWED_ORIGINS.some((pattern) => pattern.test(originHeader));
}

function corsHeaders(originHeader) {
  return {
    "Access-Control-Allow-Origin": originHeader || "*",
    "Access-Control-Allow-Methods": "GET, POST, PUT, PATCH, DELETE, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type, Accept, X-Teams256-Bridge-Token",
    "Access-Control-Max-Age": "600",
    Vary: "Origin",
  };
}

function normalizeBaseUrl(raw) {
  const candidate = String(raw ?? "").trim();
  if (!candidate) return DEFAULT_BASE_URL;
  let parsed;
  try {
    parsed = new URL(candidate);
  } catch {
    return null;
  }
  const hostname = parsed.hostname.toLowerCase().replace(/^\[(.*)\]$/, "$1");
  const isLoopback = LOOPBACK_HOSTS.has(hostname);
  if (parsed.protocol !== "https:" && !(parsed.protocol === "http:" && isLoopback)) {
    return null;
  }
  if (parsed.username || parsed.password) return null;
  return parsed.origin;
}

function pinnedBaseUrl() {
  return normalizeBaseUrl(process.env.TEAMS256_ADMIN_URL) ?? DEFAULT_BASE_URL;
}

function extractTokenFromInput(raw) {
  const trimmed = String(raw ?? "").trim();
  if (SESSION_TOKEN_PATTERN.test(trimmed)) return trimmed;
  const match = new RegExp(
    `(?:^|[\\s;,])${SESSION_COOKIE_NAME}=([A-Za-z0-9_-]{43})(?:$|[\\s;,])`,
  ).exec(trimmed);
  return match?.[1] ?? null;
}

function extractTokenFromHeaders(headers) {
  const setCookies =
    typeof headers.getSetCookie === "function"
      ? headers.getSetCookie()
      : headers.get("set-cookie")
        ? [headers.get("set-cookie")]
        : [];
  for (const header of setCookies) {
    const match = new RegExp(
      `(?:^|[\\s;,])${SESSION_COOKIE_NAME}=([A-Za-z0-9_-]{43})(?:$|[\\s;,])`,
    ).exec(header);
    if (match?.[1]) return match[1];
  }
  return null;
}

function validateProxyPath(rawSuffix) {
  const normalized = rawSuffix.replace(/^\/+/, "");
  if (
    !normalized ||
    normalized.includes("..") ||
    normalized.includes("\\") ||
    normalized.includes("\0") ||
    normalized.includes("?") ||
    normalized.includes("#")
  ) {
    return null;
  }
  return ALLOWED_PROXY_PATTERNS.some((pattern) => pattern.test(normalized)) ? normalized : null;
}

function validatePredictPath(rawSuffix, method) {
  const normalized = rawSuffix.replace(/^\/+/, "");
  if (
    !normalized ||
    normalized.includes("..") ||
    normalized.includes("\\") ||
    normalized.includes("\0") ||
    normalized.includes("?") ||
    normalized.includes("#")
  ) {
    return null;
  }
  if (method === "DELETE" && !ALLOWED_PREDICT_DELETE_PATTERN.test(normalized)) {
    return null;
  }
  return ALLOWED_PREDICT_PATTERNS.some((pattern) => pattern.test(normalized)) ? normalized : null;
}

function readStoredSession() {
  try {
    const raw = NodeFS.readFileSync(SESSION_FILE, "utf8");
    const parsed = JSON.parse(raw);
    const token = extractTokenFromInput(parsed?.token);
    const baseUrl = pinnedBaseUrl();
    if (!token) return null;
    return { token, baseUrl };
  } catch {
    return null;
  }
}

function writeStoredSession(token, baseUrl) {
  NodeFS.mkdirSync(STATE_DIR, { recursive: true });
  NodeFS.writeFileSync(SESSION_FILE, JSON.stringify({ token, baseUrl, savedAt: Date.now() }), {
    encoding: "utf8",
    mode: 0o600,
  });
}

function clearStoredSession() {
  try {
    NodeFS.rmSync(SESSION_FILE, { force: true });
  } catch {}
}

function parseJsonObject(text) {
  try {
    const parsed = JSON.parse(text);
    return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? parsed : null;
  } catch {
    return null;
  }
}

function extractOwner(payload) {
  const owner = payload?.owner;
  if (owner && typeof owner.id === "string" && typeof owner.username === "string") {
    return { id: owner.id, username: owner.username };
  }
  return null;
}

function extractError(payload, fallback) {
  return typeof payload?.error === "string" && payload.error.trim().length > 0
    ? payload.error.trim()
    : fallback;
}

async function readRequestBody(req) {
  const chunks = [];
  let total = 0;
  for await (const chunk of req) {
    total += chunk.length;
    if (total > MAX_BODY_BYTES) {
      throw new Error("Request body too large.");
    }
    chunks.push(chunk);
  }
  return Buffer.concat(chunks).toString("utf8");
}

function sendJson(res, status, body, originHeader) {
  const text = JSON.stringify(body);
  res.writeHead(status, {
    ...corsHeaders(originHeader),
    "Content-Type": "application/json; charset=utf-8",
    "Cache-Control": "private, no-store",
    "X-Content-Type-Options": "nosniff",
  });
  res.end(text);
}

async function verifyOwnerSession(baseUrl, token) {
  const upstream = await fetch(`${baseUrl}/api/admin/session`, {
    method: "GET",
    headers: {
      Cookie: `${SESSION_COOKIE_NAME}=${token}`,
      Origin: baseUrl,
      Accept: "application/json",
    },
  });
  const text = await upstream.text();
  const payload = parseJsonObject(text);
  const owner = upstream.status === 200 ? extractOwner(payload) : null;
  return {
    status: upstream.status,
    owner,
    error: extractError(
      payload,
      upstream.status === 401 || upstream.status === 403
        ? "Sign in with the 256teams site owner account."
        : `256teams returned HTTP ${upstream.status}.`,
    ),
  };
}

async function handleRequest(req, res) {
  const originHeader = typeof req.headers.origin === "string" ? req.headers.origin : undefined;
  const fetchSiteHeader =
    typeof req.headers["sec-fetch-site"] === "string" ? req.headers["sec-fetch-site"] : undefined;

  if (!isHostAllowed(req.headers.host)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: "Invalid Host header." }));
    return;
  }

  if (!isOriginAllowed(originHeader, fetchSiteHeader)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: "Origin not allowed." }));
    return;
  }

  if (req.method === "OPTIONS") {
    res.writeHead(204, corsHeaders(originHeader));
    res.end();
    return;
  }

  const url = new URL(req.url || "/", `http://${HOST}:${PORT}`);

  if (req.method === "GET" && url.pathname === "/health") {
    sendJson(res, 200, { ok: true, service: "256teams-t3-bridge", port: PORT }, originHeader);
    return;
  }

  if (!hasValidBridgeToken(req.headers[BRIDGE_TOKEN_HEADER])) {
    sendJson(res, 401, { error: "Missing or invalid local bridge token." }, originHeader);
    return;
  }

  const baseUrl = pinnedBaseUrl();

  if (req.method === "GET" && url.pathname === "/api/256teams-admin/auth/status") {
    const stored = readStoredSession();
    if (!stored) {
      sendJson(res, 200, { authenticated: false, baseUrl }, originHeader);
      return;
    }
    try {
      const checked = await verifyOwnerSession(baseUrl, stored.token);
      if (checked.owner) {
        sendJson(res, 200, { authenticated: true, owner: checked.owner, baseUrl }, originHeader);
        return;
      }
      if (checked.status === 401 || checked.status === 403) {
        clearStoredSession();
      }
      sendJson(
        res,
        200,
        {
          authenticated: false,
          expired: checked.status === 401 || checked.status === 403,
          error: checked.error,
          baseUrl,
        },
        originHeader,
      );
    } catch {
      sendJson(
        res,
        200,
        {
          authenticated: false,
          baseUrl,
          error: "Could not reach 256teams to verify your session.",
        },
        originHeader,
      );
    }
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/256teams-admin/auth/login") {
    const body = parseJsonObject(await readRequestBody(req));
    const identifier = typeof body?.identifier === "string" ? body.identifier.trim() : "";
    const password = typeof body?.password === "string" ? body.password : "";
    if (!identifier || !password) {
      sendJson(
        res,
        400,
        { error: "Enter your owner username or email and password." },
        originHeader,
      );
      return;
    }
    const upstream = await fetch(`${baseUrl}/api/challenge/login`, {
      method: "POST",
      headers: {
        Origin: baseUrl,
        Accept: "application/json",
        "Content-Type": "application/json; charset=utf-8",
      },
      body: JSON.stringify({ identifier, password }),
    });
    const text = await upstream.text();
    const payload = parseJsonObject(text);
    if (!upstream.ok) {
      sendJson(
        res,
        upstream.status,
        { error: extractError(payload, "Sign-in failed.") },
        originHeader,
      );
      return;
    }
    const token = extractTokenFromHeaders(upstream.headers);
    if (!token) {
      sendJson(
        res,
        502,
        { error: "256teams signed in without returning a session cookie." },
        originHeader,
      );
      return;
    }
    const verified = await verifyOwnerSession(baseUrl, token);
    if (!verified.owner) {
      sendJson(
        res,
        verified.status === 401 || verified.status === 403 ? verified.status : 403,
        { error: verified.error },
        originHeader,
      );
      return;
    }
    writeStoredSession(token, baseUrl);
    sendJson(res, 200, { authenticated: true, owner: verified.owner, baseUrl }, originHeader);
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/256teams-admin/auth/session") {
    const body = parseJsonObject(await readRequestBody(req));
    const token = extractTokenFromInput(typeof body?.token === "string" ? body.token : "");
    if (!token) {
      sendJson(
        res,
        400,
        { error: "Paste a valid 43-character __Host-world256_session token (or cookie value)." },
        originHeader,
      );
      return;
    }
    const verified = await verifyOwnerSession(baseUrl, token);
    if (!verified.owner) {
      sendJson(
        res,
        verified.status === 401 || verified.status === 403 ? verified.status : 403,
        { error: verified.error },
        originHeader,
      );
      return;
    }
    writeStoredSession(token, baseUrl);
    sendJson(res, 200, { authenticated: true, owner: verified.owner, baseUrl }, originHeader);
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/256teams-admin/auth/logout") {
    const stored = readStoredSession();
    if (stored) {
      await fetch(`${baseUrl}/api/challenge/logout`, {
        method: "POST",
        headers: {
          Cookie: `${SESSION_COOKIE_NAME}=${stored.token}`,
          Origin: baseUrl,
        },
      }).catch(() => undefined);
    }
    clearStoredSession();
    sendJson(res, 200, { authenticated: false }, originHeader);
    return;
  }

  if ((req.method === "GET" || req.method === "POST") && url.pathname.startsWith(PROXY_PREFIX)) {
    const suffix = validateProxyPath(url.pathname.slice(PROXY_PREFIX.length));
    if (!suffix) {
      sendJson(res, 404, { error: "Unknown 256teams admin endpoint." }, originHeader);
      return;
    }
    const stored = readStoredSession();
    if (!stored) {
      sendJson(res, 401, { error: "Sign in to 256teams Admin first." }, originHeader);
      return;
    }
    const bodyText = req.method === "POST" ? await readRequestBody(req) : undefined;
    const upstream = await fetch(`${baseUrl}/api/admin/${suffix}${url.search}`, {
      method: req.method,
      headers: {
        Cookie: `${SESSION_COOKIE_NAME}=${stored.token}`,
        Origin: baseUrl,
        Accept: "application/json, image/*",
        ...(bodyText !== undefined ? { "Content-Type": "application/json; charset=utf-8" } : {}),
      },
      ...(bodyText !== undefined ? { body: bodyText } : {}),
    });
    const contentType = upstream.headers.get("content-type") || "application/json; charset=utf-8";
    if (contentType.toLowerCase().startsWith("image/")) {
      const bytes = Buffer.from(await upstream.arrayBuffer());
      res.writeHead(upstream.status, {
        ...corsHeaders(originHeader),
        "Content-Type": contentType,
        "Cache-Control": "private, no-store",
        "X-Content-Type-Options": "nosniff",
        "Content-Security-Policy": "default-src 'none'",
      });
      res.end(bytes);
      return;
    }
    const text = await upstream.text();
    res.writeHead(upstream.status, {
      ...corsHeaders(originHeader),
      "Content-Type": contentType,
      "Cache-Control": "private, no-store",
      "X-Content-Type-Options": "nosniff",
    });
    res.end(text);
    return;
  }

  if (
    (req.method === "GET" ||
      req.method === "POST" ||
      req.method === "PUT" ||
      req.method === "PATCH" ||
      req.method === "DELETE") &&
    url.pathname.startsWith(PREDICT_PREFIX)
  ) {
    const suffix = validatePredictPath(url.pathname.slice(PREDICT_PREFIX.length), req.method);
    if (!suffix) {
      sendJson(res, 404, { error: "Unknown 256teams predictor endpoint." }, originHeader);
      return;
    }
    const stored = readStoredSession();
    if (!stored) {
      sendJson(res, 401, { error: "Sign in to 256teams Admin first." }, originHeader);
      return;
    }
    const hasBody = req.method === "POST" || req.method === "PUT" || req.method === "PATCH";
    const bodyText = hasBody ? await readRequestBody(req) : undefined;
    const upstreamPath = suffix === "landing" ? "/api/predict" : `/api/predict/${suffix}`;
    const upstream = await fetch(`${baseUrl}${upstreamPath}${url.search}`, {
      method: req.method,
      headers: {
        Cookie: `${SESSION_COOKIE_NAME}=${stored.token}`,
        Origin: baseUrl,
        Accept: "application/json",
        ...(bodyText !== undefined ? { "Content-Type": "application/json; charset=utf-8" } : {}),
      },
      ...(bodyText !== undefined ? { body: bodyText } : {}),
    });
    const contentType = upstream.headers.get("content-type") || "application/json; charset=utf-8";
    const text = await upstream.text();
    res.writeHead(upstream.status, {
      ...corsHeaders(originHeader),
      "Content-Type": contentType,
      "Cache-Control": "private, no-store",
      "X-Content-Type-Options": "nosniff",
    });
    res.end(text);
    return;
  }

  sendJson(res, 404, { error: "Not found." }, originHeader);
}

const server = NodeHttp.createServer((req, res) => {
  void handleRequest(req, res).catch((error) => {
    const originHeader = typeof req.headers.origin === "string" ? req.headers.origin : undefined;
    const detail = error instanceof Error ? error.message : String(error);
    console.error("[256teams-bridge] request failed:", detail);
    if (!res.headersSent) {
      sendJson(
        res,
        502,
        { error: "Could not reach 256teams right now. Check your connection and try again." },
        originHeader,
      );
    }
  });
});

server.on("error", (error) => {
  if (error && typeof error === "object" && "code" in error && error.code === "EADDRINUSE") {
    console.log(`[256teams-bridge] already listening on http://${HOST}:${PORT}`);
    process.exit(0);
  }
  console.error("[256teams-bridge] server error:", error);
  process.exit(1);
});

server.listen(PORT, HOST, () => {
  console.log(`[256teams-bridge] listening on http://${HOST}:${PORT}`);
});
