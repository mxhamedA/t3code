#!/usr/bin/env node
import * as NodeFS from "node:fs";
import * as NodeOS from "node:os";
import * as NodePath from "node:path";
import * as NodeReadline from "node:readline";

const BRIDGE_ORIGIN = "http://127.0.0.1:25680";
const BRIDGE_TOKEN_PATH = NodePath.join(NodeOS.homedir(), ".t3-256teams", "bridge-token");
const SERVER_INFO = { name: "teams256-admin", version: "1.0.0" };
const UUID_PATTERN = /^[0-9a-f-]{36}$/i;

function readBridgeToken() {
  try {
    return NodeFS.readFileSync(BRIDGE_TOKEN_PATH, "utf8").trim();
  } catch {
    return "";
  }
}

async function bridgeGet(pathname, searchParams, prefix = "proxy") {
  const token = readBridgeToken();
  if (!token) {
    throw new Error(
      `Bridge token not found at ${BRIDGE_TOKEN_PATH}. Start scripts/teams256-bridge-start.vbs first.`,
    );
  }
  const url = new URL(
    `/api/256teams-admin/${prefix}/${pathname.replace(/^\/+/, "")}`,
    BRIDGE_ORIGIN,
  );
  if (searchParams) {
    for (const [key, value] of Object.entries(searchParams)) {
      if (value !== undefined && value !== null && String(value).trim() !== "") {
        url.searchParams.set(key, String(value).trim());
      }
    }
  }
  const response = await fetch(url, {
    method: "GET",
    headers: {
      Accept: "application/json",
      "X-Teams256-Bridge-Token": token,
    },
  });
  const text = await response.text();
  let parsed = null;
  try {
    parsed = text ? JSON.parse(text) : null;
  } catch {
    parsed = text;
  }
  if (!response.ok) {
    const message =
      parsed && typeof parsed === "object" && "error" in parsed && typeof parsed.error === "string"
        ? parsed.error
        : `HTTP ${response.status}`;
    throw new Error(`256teams bridge error (${response.status}): ${message}`);
  }
  return parsed;
}

function requireUuid(value, label) {
  if (typeof value !== "string" || !UUID_PATTERN.test(value.trim())) {
    throw new Error(`${label} must be a valid UUID.`);
  }
  return value.trim();
}

function optionalPositiveInt(value) {
  if (value === undefined || value === null) return undefined;
  const num = Number(value);
  if (!Number.isInteger(num) || num < 1) return undefined;
  return num;
}

const TOOLS = [
  {
    name: "teams256_overview",
    description:
      "Read-only live 256teams owner overview: total players, clubs, gems, coins, active members, open feedback counts by status, service health, and recent open reports.",
    inputSchema: { type: "object", properties: {}, additionalProperties: false },
  },
  {
    name: "teams256_list_feedback",
    description:
      "Read-only search/list of 256teams player feedback reports filtered by status, category, text query, and page.",
    inputSchema: {
      type: "object",
      properties: {
        status: {
          type: "string",
          enum: ["open", "new", "in_progress", "on_hold", "done", "dismissed", "all"],
          description: "Filter by status (default: open).",
        },
        category: {
          type: "string",
          enum: ["bug", "feature", "general", "other"],
          description: "Optional feedback category.",
        },
        q: { type: "string", description: "Optional search query matching message or submitter." },
        page: { type: "integer", minimum: 1, description: "1-indexed page number (default: 1)." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "teams256_get_feedback",
    description: "Read-only full details of a single 256teams feedback report by its UUID.",
    inputSchema: {
      type: "object",
      properties: {
        reportId: { type: "string", description: "Feedback report UUID." },
      },
      required: ["reportId"],
      additionalProperties: false,
    },
  },
  {
    name: "teams256_search_players",
    description:
      "Read-only search of 256teams player accounts by username, email, or UUID. Returns balances, club summary, membership, and moderation flags.",
    inputSchema: {
      type: "object",
      properties: {
        q: { type: "string", description: "Username, email, or account UUID search query." },
        page: { type: "integer", minimum: 1, description: "1-indexed page number (default: 1)." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "teams256_get_player",
    description:
      "Read-only full profile of one 256teams player account by UUID (balances, club, paid/gifted membership, ban/rename moderation state).",
    inputSchema: {
      type: "object",
      properties: {
        accountId: { type: "string", description: "Player account UUID." },
      },
      required: ["accountId"],
      additionalProperties: false,
    },
  },
  {
    name: "teams256_get_player_cards",
    description:
      "Read-only view of a player's Club World card catalogue with owned quantities and active loans.",
    inputSchema: {
      type: "object",
      properties: {
        accountId: { type: "string", description: "Player account UUID." },
        type: {
          type: "string",
          enum: ["icons", "ucl-md1", "ucl-md2", "ucl-md3", "ucl-md4", "ucl-md5", "all"],
          description: "Card set filter (default: all).",
        },
        q: { type: "string", description: "Optional player/club/position search query." },
        page: { type: "integer", minimum: 1, description: "1-indexed page number (default: 1)." },
      },
      required: ["accountId"],
      additionalProperties: false,
    },
  },
  {
    name: "teams256_get_player_predictor",
    description:
      "Read-only inspection of a player's Predictor league, seasons, rounds, submitted scores, and awarded points.",
    inputSchema: {
      type: "object",
      properties: {
        accountId: { type: "string", description: "Player account UUID." },
        season: { type: "integer", description: "Optional season year." },
        round: { type: "integer", description: "Optional round ID." },
      },
      required: ["accountId"],
      additionalProperties: false,
    },
  },
  {
    name: "teams256_list_audit",
    description:
      "Read-only 256teams owner audit log entries, optionally filtered by target UUID (account, feedback report, or rule).",
    inputSchema: {
      type: "object",
      properties: {
        target: { type: "string", description: "Optional target ID filter." },
        page: { type: "integer", minimum: 1, description: "1-indexed page number (default: 1)." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "teams256_predictor_league",
    description:
      "Read-only live Amenyah's Predictor League (or any league by slug/id) hub: fixtures, kickoff times, lock/result/scoring statuses, odds, available gameweeks, overall & gameweek standings.",
    inputSchema: {
      type: "object",
      properties: {
        leagueId: {
          type: "string",
          description: "League slug or ID (default: amenyah-predictor-league).",
        },
        gameweek: {
          type: "integer",
          minimum: 1,
          description: "Optional gameweek or UCL round ID.",
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "teams256_predictor_member_week",
    description:
      "Read-only inspection of one league member's exact picks, scores, and points for a specific gameweek.",
    inputSchema: {
      type: "object",
      properties: {
        leagueId: {
          type: "string",
          description: "League slug or ID (default: amenyah-predictor-league).",
        },
        gameweek: { type: "integer", minimum: 1, description: "Gameweek / round ID." },
        memberId: { type: "string", description: "Member account UUID." },
      },
      required: ["gameweek", "memberId"],
      additionalProperties: false,
    },
  },
];

async function runTool(name, args) {
  const input = args && typeof args === "object" ? args : {};
  switch (name) {
    case "teams256_overview":
      return bridgeGet("overview");
    case "teams256_list_feedback":
      return bridgeGet("feedback", {
        status: typeof input.status === "string" ? input.status : "open",
        category: typeof input.category === "string" ? input.category : undefined,
        q: typeof input.q === "string" ? input.q : undefined,
        page: optionalPositiveInt(input.page) ?? 1,
      });
    case "teams256_get_feedback": {
      const reportId = requireUuid(input.reportId, "reportId");
      return bridgeGet(`feedback/${reportId}`);
    }
    case "teams256_search_players":
      return bridgeGet("accounts", {
        q: typeof input.q === "string" ? input.q : undefined,
        page: optionalPositiveInt(input.page) ?? 1,
      });
    case "teams256_get_player": {
      const accountId = requireUuid(input.accountId, "accountId");
      return bridgeGet(`accounts/${accountId}`);
    }
    case "teams256_get_player_cards": {
      const accountId = requireUuid(input.accountId, "accountId");
      return bridgeGet(`accounts/${accountId}/cards`, {
        type: typeof input.type === "string" ? input.type : "all",
        q: typeof input.q === "string" ? input.q : undefined,
        page: optionalPositiveInt(input.page) ?? 1,
      });
    }
    case "teams256_get_player_predictor": {
      const accountId = requireUuid(input.accountId, "accountId");
      return bridgeGet(`accounts/${accountId}/predictor`, {
        season: optionalPositiveInt(input.season),
        round: optionalPositiveInt(input.round),
      });
    }
    case "teams256_list_audit":
      return bridgeGet("history", {
        target: typeof input.target === "string" ? input.target : undefined,
        page: optionalPositiveInt(input.page) ?? 1,
      });
    case "teams256_predictor_league": {
      const leagueId =
        typeof input.leagueId === "string" && /^[a-z0-9-]+$/i.test(input.leagueId.trim())
          ? input.leagueId.trim()
          : "amenyah-predictor-league";
      return bridgeGet(
        `leagues/${leagueId}`,
        { gameweek: optionalPositiveInt(input.gameweek) },
        "predict",
      );
    }
    case "teams256_predictor_member_week": {
      const leagueId =
        typeof input.leagueId === "string" && /^[a-z0-9-]+$/i.test(input.leagueId.trim())
          ? input.leagueId.trim()
          : "amenyah-predictor-league";
      const gameweek = optionalPositiveInt(input.gameweek);
      if (!gameweek) throw new Error("gameweek must be a positive integer.");
      const memberId = requireUuid(input.memberId, "memberId");
      return bridgeGet(
        `leagues/${leagueId}/weeks/${gameweek}/members/${memberId}/scores`,
        undefined,
        "predict",
      );
    }
    default:
      throw new Error(`Unknown tool: ${name}`);
  }
}

function writeMessage(payload) {
  process.stdout.write(`${JSON.stringify(payload)}\n`);
}

async function handleRequest(message) {
  if (!message || typeof message !== "object") return;
  const id = message.id;
  const method = message.method;

  if (method === "notifications/initialized") {
    return;
  }

  if (method === "initialize") {
    const requestedVersion =
      typeof message.params?.protocolVersion === "string"
        ? message.params.protocolVersion
        : "2024-11-05";
    writeMessage({
      jsonrpc: "2.0",
      id,
      result: {
        protocolVersion: requestedVersion,
        capabilities: { tools: {} },
        serverInfo: SERVER_INFO,
      },
    });
    return;
  }

  if (method === "ping") {
    writeMessage({ jsonrpc: "2.0", id, result: {} });
    return;
  }

  if (method === "tools/list") {
    writeMessage({ jsonrpc: "2.0", id, result: { tools: TOOLS } });
    return;
  }

  if (method === "tools/call") {
    const toolName = typeof message.params?.name === "string" ? message.params.name : "";
    const toolArgs = message.params?.arguments;
    try {
      const data = await runTool(toolName, toolArgs);
      writeMessage({
        jsonrpc: "2.0",
        id,
        result: {
          content: [{ type: "text", text: JSON.stringify(data, null, 2) }],
        },
      });
    } catch (cause) {
      writeMessage({
        jsonrpc: "2.0",
        id,
        result: {
          isError: true,
          content: [
            {
              type: "text",
              text: cause instanceof Error ? cause.message : "Tool execution failed.",
            },
          ],
        },
      });
    }
    return;
  }

  if (id !== undefined) {
    writeMessage({
      jsonrpc: "2.0",
      id,
      error: { code: -32601, message: `Method not found: ${String(method)}` },
    });
  }
}

const rl = NodeReadline.createInterface({
  input: process.stdin,
  crlfDelay: Infinity,
});

rl.on("line", (line) => {
  const trimmed = line.trim();
  if (!trimmed) return;
  let parsed;
  try {
    parsed = JSON.parse(trimmed);
  } catch {
    return;
  }
  void handleRequest(parsed);
});
