import { AuthOrchestrationOperateScope } from "@t3tools/contracts/auth";
import * as Clock from "effect/Clock";
import * as Effect from "effect/Effect";
import * as FileSystem from "effect/FileSystem";
import * as HttpClient from "effect/http/HttpClient";
import * as HttpClientRequest from "effect/http/HttpClientRequest";
import * as HttpMiddleware from "effect/http/HttpMiddleware";
import * as HttpRouter from "effect/http/HttpRouter";
import * as HttpServerRequest from "effect/http/HttpServerRequest";
import * as HttpServerRespondable from "effect/http/HttpServerRespondable";
import * as HttpServerResponse from "effect/http/HttpServerResponse";
import * as Layer from "effect/Layer";
import * as Option from "effect/Option";
import * as Path from "effect/Path";
import * as Schema from "effect/Schema";

import * as ServerConfig from "../config.ts";
import { API_MAX_BODY_BYTES, authenticateRawRouteWithScope } from "../http.ts";
import { requestUrl } from "../requestUrl.ts";

export const DEFAULT_TEAMS_ADMIN_BASE_URL = "https://www.256teams.com";
const SESSION_COOKIE_NAME = "__Host-world256_session";
const SESSION_TOKEN_PATTERN = /^[A-Za-z0-9_-]{43}$/;
const SESSION_FILE_NAME = "256teams-admin-session.json";
const PROXY_ROUTE_PREFIX = "/api/256teams-admin/proxy/";
const PREDICT_ROUTE_PREFIX = "/api/256teams-admin/predict/";
const LOOPBACK_HOSTS = new Set(["127.0.0.1", "localhost", "::1"]);

const ALLOWED_PROXY_PATTERNS: ReadonlyArray<RegExp> = [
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
  /^predictor\/custom-fixtures$/,
  /^predictor\/custom-fixtures\/\d+\/(?:result|override)$/,
];

const ALLOWED_PREDICT_PATTERNS: ReadonlyArray<RegExp> = [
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

const StoredSessionSchema = Schema.Struct({
  token: Schema.String,
  baseUrl: Schema.String,
  savedAt: Schema.Number,
});
type StoredSession = typeof StoredSessionSchema.Type;
const StoredSessionJson = Schema.fromJsonString(StoredSessionSchema);
const decodeStoredSession = Schema.decodeUnknownEffect(StoredSessionJson);
const encodeStoredSession = Schema.encodeEffect(StoredSessionJson);
const LoginPayloadJson = Schema.fromJsonString(
  Schema.Struct({ identifier: Schema.String, password: Schema.String }),
);
const encodeLoginPayload = Schema.encodeEffect(LoginPayloadJson);

const NO_STORE_HEADERS = {
  "Cache-Control": "private, no-store",
  "X-Content-Type-Options": "nosniff",
} as const;

export function normalizeTeamsAdminBaseUrl(raw?: string | null): string | null {
  const candidate = (raw ?? "").trim();
  if (!candidate) return DEFAULT_TEAMS_ADMIN_BASE_URL;
  let parsed: URL;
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

export function extractSessionTokenFromInput(raw: string): string | null {
  const trimmed = raw.trim();
  if (SESSION_TOKEN_PATTERN.test(trimmed)) return trimmed;
  const cookieMatch = new RegExp(
    `(?:^|[\\s;,])${SESSION_COOKIE_NAME}=([A-Za-z0-9_-]{43})(?:$|[\\s;,])`,
  ).exec(trimmed);
  return cookieMatch?.[1] ?? null;
}

export function extractSessionTokenFromSetCookie(
  headerValue: string | ReadonlyArray<string> | undefined,
): string | null {
  if (headerValue === undefined) return null;
  const values = Array.isArray(headerValue) ? headerValue : [headerValue];
  for (const value of values) {
    const match = new RegExp(
      `(?:^|[\\s;,])${SESSION_COOKIE_NAME}=([A-Za-z0-9_-]{43})(?:$|[\\s;,])`,
    ).exec(value);
    if (match?.[1]) return match[1];
  }
  return null;
}

export function validateTeamsAdminProxyPath(rawSuffix: string): string | null {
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

export function validateTeamsPredictProxyPath(
  rawSuffix: string,
  method: "GET" | "POST" | "PUT" | "PATCH" | "DELETE" = "GET",
): string | null {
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

function defaultBaseUrl(): string {
  return normalizeTeamsAdminBaseUrl(process.env.TEAMS256_ADMIN_URL) ?? DEFAULT_TEAMS_ADMIN_BASE_URL;
}

const sessionFilePath = Effect.gen(function* () {
  const config = yield* ServerConfig.ServerConfig;
  const path = yield* Path.Path;
  return path.join(config.stateDir, SESSION_FILE_NAME);
});

const readStoredSession = Effect.gen(function* () {
  const fs = yield* FileSystem.FileSystem;
  const filePath = yield* sessionFilePath;
  return yield* fs.readFileString(filePath).pipe(
    Effect.flatMap(decodeStoredSession),
    Effect.map((session): StoredSession | null => {
      const token = extractSessionTokenFromInput(session.token);
      if (!token) return null;
      return { token, baseUrl: defaultBaseUrl(), savedAt: session.savedAt };
    }),
    Effect.orElseSucceed(() => null),
  );
});

const writeStoredSession = Effect.fn("TeamsAdmin.writeStoredSession")(function* (
  session: StoredSession,
) {
  const fs = yield* FileSystem.FileSystem;
  const path = yield* Path.Path;
  const filePath = yield* sessionFilePath;
  const serialized = yield* encodeStoredSession(session);
  yield* fs.makeDirectory(path.dirname(filePath), { recursive: true });
  yield* fs.writeFileString(filePath, serialized, { mode: 0o600 });
});

const clearStoredSession = Effect.gen(function* () {
  const fs = yield* FileSystem.FileSystem;
  const filePath = yield* sessionFilePath;
  yield* fs.remove(filePath, { force: true }).pipe(Effect.ignore);
});

function jsonResponse(body: unknown, status = 200): HttpServerResponse.HttpServerResponse {
  return HttpServerResponse.text(JSON.stringify(body), {
    status,
    contentType: "application/json; charset=utf-8",
    headers: NO_STORE_HEADERS,
  });
}

function parseJsonRecord(text: string): Record<string, unknown> | null {
  try {
    const parsed: unknown = JSON.parse(text);
    return parsed !== null && typeof parsed === "object" && !Array.isArray(parsed)
      ? (parsed as Record<string, unknown>)
      : null;
  } catch {
    return null;
  }
}

function extractOwner(
  payload: Record<string, unknown> | null,
): { id: string; username: string } | null {
  if (!payload) return null;
  const owner = payload.owner;
  if (!owner || typeof owner !== "object") return null;
  const { id, username } = owner as Record<string, unknown>;
  if (typeof id !== "string" || typeof username !== "string") return null;
  return { id, username };
}

function extractErrorMessage(payload: Record<string, unknown> | null, fallback: string): string {
  return typeof payload?.error === "string" && payload.error.trim().length > 0
    ? payload.error.trim()
    : fallback;
}

const verifyOwnerSession = Effect.fn("TeamsAdmin.verifyOwnerSession")(function* (
  baseUrl: string,
  token: string,
) {
  const httpClient = yield* HttpClient.HttpClient;
  const request = HttpClientRequest.get(`${baseUrl}/api/admin/session`).pipe(
    HttpClientRequest.setHeader("Cookie", `${SESSION_COOKIE_NAME}=${token}`),
    HttpClientRequest.setHeader("Origin", baseUrl),
    HttpClientRequest.setHeader("Accept", "application/json"),
  );
  const response = yield* httpClient.execute(request);
  const text = yield* response.text;
  const payload = parseJsonRecord(text);
  const owner = response.status === 200 ? extractOwner(payload) : null;
  return {
    status: response.status,
    owner,
    error: extractErrorMessage(
      payload,
      response.status === 401 || response.status === 403
        ? "Sign in with the 256teams site owner account."
        : `256teams returned HTTP ${response.status}.`,
    ),
  };
});

function withRouteGuards<A, R>(effect: Effect.Effect<HttpServerResponse.HttpServerResponse, A, R>) {
  return effect.pipe(
    Effect.catchTags({
      EnvironmentAuthInvalidError: HttpServerRespondable.toResponse,
      EnvironmentInternalError: HttpServerRespondable.toResponse,
      EnvironmentScopeRequiredError: HttpServerRespondable.toResponse,
    } as never),
    Effect.catch((error) => {
      const detail = error instanceof Error ? error.message : String(error);
      return Effect.logWarning("256teams admin request failed", { detail }).pipe(
        Effect.as(
          jsonResponse(
            { error: "Could not reach 256teams right now. Check your connection and try again." },
            502,
          ),
        ),
      );
    }),
    HttpMiddleware.decompression({ maxDecompressedSize: API_MAX_BODY_BYTES }),
  );
}

const statusRoute = HttpRouter.add(
  "GET",
  "/api/256teams-admin/auth/status",
  withRouteGuards(
    Effect.gen(function* () {
      yield* authenticateRawRouteWithScope(AuthOrchestrationOperateScope);
      const stored = yield* readStoredSession;
      if (!stored) {
        return jsonResponse({ authenticated: false, baseUrl: defaultBaseUrl() });
      }
      const checked = yield* verifyOwnerSession(stored.baseUrl, stored.token).pipe(
        Effect.map((result) => ({ ok: true as const, result })),
        Effect.orElseSucceed(() => ({ ok: false as const })),
      );
      if (!checked.ok) {
        return jsonResponse({
          authenticated: false,
          baseUrl: stored.baseUrl,
          error: "Could not reach 256teams to verify your session.",
        });
      }
      if (checked.result.owner) {
        return jsonResponse({
          authenticated: true,
          owner: checked.result.owner,
          baseUrl: stored.baseUrl,
        });
      }
      if (checked.result.status === 401 || checked.result.status === 403) {
        yield* clearStoredSession;
      }
      return jsonResponse({
        authenticated: false,
        expired: checked.result.status === 401 || checked.result.status === 403,
        error: checked.result.error,
        baseUrl: stored.baseUrl,
      });
    }),
  ),
);

const loginRoute = HttpRouter.add(
  "POST",
  "/api/256teams-admin/auth/login",
  withRouteGuards(
    Effect.gen(function* () {
      yield* authenticateRawRouteWithScope(AuthOrchestrationOperateScope);
      const request = yield* HttpServerRequest.HttpServerRequest;
      const bodyText = yield* request.text;
      const body = parseJsonRecord(bodyText);
      const identifier = typeof body?.identifier === "string" ? body.identifier.trim() : "";
      const password = typeof body?.password === "string" ? body.password : "";
      const baseUrl = defaultBaseUrl();
      if (!identifier || !password) {
        return jsonResponse({ error: "Enter your owner username or email and password." }, 400);
      }

      const httpClient = yield* HttpClient.HttpClient;
      const encodedLogin = yield* encodeLoginPayload({ identifier, password });
      const upstreamRequest = HttpClientRequest.post(`${baseUrl}/api/challenge/login`).pipe(
        HttpClientRequest.setHeader("Origin", baseUrl),
        HttpClientRequest.setHeader("Accept", "application/json"),
        HttpClientRequest.bodyText(encodedLogin, "application/json; charset=utf-8"),
      );
      const upstreamResponse = yield* httpClient.execute(upstreamRequest);
      const upstreamText = yield* upstreamResponse.text;
      const upstreamPayload = parseJsonRecord(upstreamText);
      if (upstreamResponse.status < 200 || upstreamResponse.status >= 300) {
        return jsonResponse(
          { error: extractErrorMessage(upstreamPayload, "Sign-in failed.") },
          upstreamResponse.status,
        );
      }

      const token = extractSessionTokenFromSetCookie(upstreamResponse.headers["set-cookie"]);
      if (!token) {
        return jsonResponse(
          { error: "256teams signed in without returning a session cookie." },
          502,
        );
      }

      const verified = yield* verifyOwnerSession(baseUrl, token);
      if (!verified.owner) {
        return jsonResponse(
          { error: verified.error },
          verified.status === 401 || verified.status === 403 ? verified.status : 403,
        );
      }

      const savedAt = yield* Clock.currentTimeMillis;
      yield* writeStoredSession({ token, baseUrl, savedAt });
      return jsonResponse({ authenticated: true, owner: verified.owner, baseUrl });
    }),
  ),
);

const sessionTokenRoute = HttpRouter.add(
  "POST",
  "/api/256teams-admin/auth/session",
  withRouteGuards(
    Effect.gen(function* () {
      yield* authenticateRawRouteWithScope(AuthOrchestrationOperateScope);
      const request = yield* HttpServerRequest.HttpServerRequest;
      const bodyText = yield* request.text;
      const body = parseJsonRecord(bodyText);
      const rawToken = typeof body?.token === "string" ? body.token : "";
      const token = extractSessionTokenFromInput(rawToken);
      const baseUrl = defaultBaseUrl();
      if (!token) {
        return jsonResponse(
          {
            error: "Paste a valid 43-character __Host-world256_session token (or cookie value).",
          },
          400,
        );
      }

      const verified = yield* verifyOwnerSession(baseUrl, token);
      if (!verified.owner) {
        return jsonResponse(
          { error: verified.error },
          verified.status === 401 || verified.status === 403 ? verified.status : 403,
        );
      }

      const savedAt = yield* Clock.currentTimeMillis;
      yield* writeStoredSession({ token, baseUrl, savedAt });
      return jsonResponse({ authenticated: true, owner: verified.owner, baseUrl });
    }),
  ),
);

const logoutRoute = HttpRouter.add(
  "POST",
  "/api/256teams-admin/auth/logout",
  withRouteGuards(
    Effect.gen(function* () {
      yield* authenticateRawRouteWithScope(AuthOrchestrationOperateScope);
      const stored = yield* readStoredSession;
      if (stored) {
        const httpClient = yield* HttpClient.HttpClient;
        yield* httpClient
          .execute(
            HttpClientRequest.post(`${stored.baseUrl}/api/challenge/logout`).pipe(
              HttpClientRequest.setHeader("Cookie", `${SESSION_COOKIE_NAME}=${stored.token}`),
              HttpClientRequest.setHeader("Origin", stored.baseUrl),
            ),
          )
          .pipe(Effect.ignore);
      }
      yield* clearStoredSession;
      return jsonResponse({ authenticated: false });
    }),
  ),
);

const handleProxyRequest = (method: "GET" | "POST") =>
  withRouteGuards(
    Effect.gen(function* () {
      yield* authenticateRawRouteWithScope(AuthOrchestrationOperateScope);
      const request = yield* HttpServerRequest.HttpServerRequest;
      const url = requestUrl(request);
      if (Option.isNone(url)) {
        return jsonResponse({ error: "Bad request." }, 400);
      }
      const rawSuffix = url.value.pathname.slice(PROXY_ROUTE_PREFIX.length);
      const suffix = validateTeamsAdminProxyPath(rawSuffix);
      if (!suffix) {
        return jsonResponse({ error: "Unknown 256teams admin endpoint." }, 404);
      }

      const stored = yield* readStoredSession;
      if (!stored) {
        return jsonResponse({ error: "Sign in to 256teams Admin first." }, 401);
      }

      const targetUrl = `${stored.baseUrl}/api/admin/${suffix}${url.value.search}`;
      let upstreamRequest =
        method === "GET"
          ? HttpClientRequest.get(targetUrl)
          : HttpClientRequest.post(targetUrl).pipe(
              HttpClientRequest.bodyText(yield* request.text, "application/json; charset=utf-8"),
            );
      upstreamRequest = upstreamRequest.pipe(
        HttpClientRequest.setHeader("Cookie", `${SESSION_COOKIE_NAME}=${stored.token}`),
        HttpClientRequest.setHeader("Origin", stored.baseUrl),
        HttpClientRequest.setHeader("Accept", "application/json, image/*"),
      );

      const httpClient = yield* HttpClient.HttpClient;
      const upstreamResponse = yield* httpClient.execute(upstreamRequest);
      const contentType =
        upstreamResponse.headers["content-type"] ?? "application/json; charset=utf-8";

      if (contentType.toLowerCase().startsWith("image/")) {
        const buffer = yield* upstreamResponse.arrayBuffer;
        return HttpServerResponse.uint8Array(new Uint8Array(buffer), {
          status: upstreamResponse.status,
          contentType,
          headers: {
            ...NO_STORE_HEADERS,
            "Content-Security-Policy": "default-src 'none'",
          },
        });
      }

      const text = yield* upstreamResponse.text;
      return HttpServerResponse.text(text, {
        status: upstreamResponse.status,
        contentType,
        headers: NO_STORE_HEADERS,
      });
    }),
  );

const proxyGetRoute = HttpRouter.add("GET", `${PROXY_ROUTE_PREFIX}*`, handleProxyRequest("GET"));
const proxyPostRoute = HttpRouter.add("POST", `${PROXY_ROUTE_PREFIX}*`, handleProxyRequest("POST"));

const handlePredictProxyRequest = (method: "GET" | "POST" | "PUT" | "PATCH" | "DELETE") =>
  withRouteGuards(
    Effect.gen(function* () {
      yield* authenticateRawRouteWithScope(AuthOrchestrationOperateScope);
      const request = yield* HttpServerRequest.HttpServerRequest;
      const url = requestUrl(request);
      if (Option.isNone(url)) {
        return jsonResponse({ error: "Bad request." }, 400);
      }
      const rawSuffix = url.value.pathname.slice(PREDICT_ROUTE_PREFIX.length);
      const suffix = validateTeamsPredictProxyPath(rawSuffix, method);
      if (!suffix) {
        return jsonResponse({ error: "Unknown 256teams predictor endpoint." }, 404);
      }

      const stored = yield* readStoredSession;
      if (!stored) {
        return jsonResponse({ error: "Sign in to 256teams Admin first." }, 401);
      }

      const upstreamPath = suffix === "landing" ? "/api/predict" : `/api/predict/${suffix}`;
      const targetUrl = `${stored.baseUrl}${upstreamPath}${url.value.search}`;
      let upstreamRequest =
        method === "GET"
          ? HttpClientRequest.get(targetUrl)
          : method === "DELETE"
            ? HttpClientRequest.delete(targetUrl)
            : method === "PUT"
              ? HttpClientRequest.put(targetUrl).pipe(
                  HttpClientRequest.bodyText(
                    yield* request.text,
                    "application/json; charset=utf-8",
                  ),
                )
              : method === "PATCH"
                ? HttpClientRequest.patch(targetUrl).pipe(
                    HttpClientRequest.bodyText(
                      yield* request.text,
                      "application/json; charset=utf-8",
                    ),
                  )
                : HttpClientRequest.post(targetUrl).pipe(
                    HttpClientRequest.bodyText(
                      yield* request.text,
                      "application/json; charset=utf-8",
                    ),
                  );
      upstreamRequest = upstreamRequest.pipe(
        HttpClientRequest.setHeader("Cookie", `${SESSION_COOKIE_NAME}=${stored.token}`),
        HttpClientRequest.setHeader("Origin", stored.baseUrl),
        HttpClientRequest.setHeader("Accept", "application/json"),
      );

      const httpClient = yield* HttpClient.HttpClient;
      const upstreamResponse = yield* httpClient.execute(upstreamRequest);
      const contentType =
        upstreamResponse.headers["content-type"] ?? "application/json; charset=utf-8";
      const text = yield* upstreamResponse.text;
      return HttpServerResponse.text(text, {
        status: upstreamResponse.status,
        contentType,
        headers: NO_STORE_HEADERS,
      });
    }),
  );

const predictGetRoute = HttpRouter.add(
  "GET",
  `${PREDICT_ROUTE_PREFIX}*`,
  handlePredictProxyRequest("GET"),
);
const predictPostRoute = HttpRouter.add(
  "POST",
  `${PREDICT_ROUTE_PREFIX}*`,
  handlePredictProxyRequest("POST"),
);
const predictPutRoute = HttpRouter.add(
  "PUT",
  `${PREDICT_ROUTE_PREFIX}*`,
  handlePredictProxyRequest("PUT"),
);
const predictPatchRoute = HttpRouter.add(
  "PATCH",
  `${PREDICT_ROUTE_PREFIX}*`,
  handlePredictProxyRequest("PATCH"),
);
const predictDeleteRoute = HttpRouter.add(
  "DELETE",
  `${PREDICT_ROUTE_PREFIX}*`,
  handlePredictProxyRequest("DELETE"),
);

export const layer = Layer.mergeAll(
  statusRoute,
  loginRoute,
  sessionTokenRoute,
  logoutRoute,
  proxyGetRoute,
  proxyPostRoute,
  predictGetRoute,
  predictPostRoute,
  predictPutRoute,
  predictPatchRoute,
  predictDeleteRoute,
);
