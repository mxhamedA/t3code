import { readDesktopPrimaryBearerToken } from "~/environments/primary/desktopAuth";
import { resolvePrimaryEnvironmentHttpUrl } from "~/environments/primary/target";
import { randomUUID } from "~/lib/utils";

export interface TeamsAdminOwner {
  readonly id: string;
  readonly username: string;
}

export interface TeamsAdminAuthStatus {
  readonly authenticated: boolean;
  readonly owner?: TeamsAdminOwner;
  readonly baseUrl: string;
  readonly expired?: boolean;
  readonly error?: string;
}

export type FeedbackStatus = "new" | "in_progress" | "on_hold" | "done" | "dismissed";
export type FeedbackFilterStatus = "open" | "all" | FeedbackStatus;
export type FeedbackPriority = "low" | "normal" | "high" | "urgent";
export type FeedbackResolutionType = "fixed" | "added" | "answered";

export interface FeedbackReport {
  readonly id: string;
  readonly accountId: string | null;
  readonly submitter: string;
  readonly category: string;
  readonly message: string;
  readonly path: string | null;
  readonly clientBuild: string | null;
  readonly cloudflareVersion: string | null;
  readonly resolutionType: FeedbackResolutionType | null;
  readonly adminMessage: string | null;
  readonly createdAt: number;
  readonly respondedAt: number | null;
  readonly readAt: number | null;
  readonly status: FeedbackStatus;
  readonly priority: FeedbackPriority;
  readonly internalNote: string;
  readonly updatedAt: number;
  readonly version: number;
  readonly canNotify: boolean;
  readonly hasScreenshot: boolean;
}

export interface FeedbackListResponse {
  readonly reports: ReadonlyArray<FeedbackReport>;
  readonly total: number;
  readonly page: number;
  readonly hasMore: boolean;
}

export interface DashboardOverviewResponse {
  readonly totals: {
    readonly players: number;
    readonly clubs: number;
    readonly gems: number;
    readonly coins: number;
    readonly members: number;
    readonly changes: number;
  };
  readonly feedback: Readonly<Record<string, number>>;
  readonly recent: ReadonlyArray<FeedbackReport>;
  readonly services: {
    readonly database: boolean;
    readonly discord: boolean;
  };
  readonly checkedAt: number;
}

export interface AdminClubSummary {
  readonly id: string;
  readonly name: string | null;
  readonly money: number;
  readonly level: number | null;
  readonly version: number;
  readonly updatedAt: number;
}

export interface AdminAccountSummary {
  readonly id: string;
  readonly username: string;
  readonly email: string | null;
  readonly createdAt: number;
  readonly banned: boolean;
  readonly usernameChangeRequired: boolean;
  readonly coins: number;
  readonly gems: number;
  readonly gemVersion: number;
  readonly club: AdminClubSummary | null;
  readonly membership: {
    readonly plan: string;
    readonly status?: string;
    readonly name?: string;
    readonly active?: boolean;
    readonly source?: string | null;
    readonly expiresAt?: number | null;
  } | null;
}

export interface AdminAccountModeration {
  readonly version: number;
  readonly banned: boolean;
  readonly banReason: string | null;
  readonly bannedAt: number | null;
  readonly renameRequired: boolean;
  readonly forcedRename: boolean;
  readonly renameMessage: string | null;
  readonly requiredAt: number | null;
  readonly blockedFragment: string | null;
}

export interface AdminAccountDetail extends Omit<AdminAccountSummary, "membership"> {
  readonly moderation: AdminAccountModeration;
  readonly membership: {
    readonly plan: string;
    readonly name: string;
    readonly active: boolean;
    readonly source: string | null;
    readonly expiresAt: number | null;
  };
  readonly paidMembership: {
    readonly plan: string;
    readonly name: string;
    readonly status: string;
    readonly active: boolean;
    readonly expiresAt: number | null;
  } | null;
  readonly membershipGrant: {
    readonly plan: string;
    readonly name: string;
    readonly status: string;
    readonly active: boolean;
    readonly expiresAt: number | null;
    readonly version: number;
  } | null;
}

export interface AdminAccountListResponse {
  readonly accounts: ReadonlyArray<AdminAccountSummary>;
  readonly total: number;
  readonly page: number;
  readonly hasMore: boolean;
}

export interface AdminCardCatalogueItem {
  readonly id: string;
  readonly name: string;
  readonly overall: number;
  readonly position: string;
  readonly club: string;
  readonly icon: boolean;
  readonly matchday: number | null;
  readonly image: string | null;
  readonly owned: number;
  readonly loanQuantity: number;
  readonly loanExpiresAt: number | null;
}

export interface AdminCardCatalogueResponse {
  readonly cards: ReadonlyArray<AdminCardCatalogueItem>;
  readonly total: number;
  readonly page: number;
  readonly hasMore: boolean;
  readonly clubVersion: number | null;
}

export interface AchievementGroupSummary {
  readonly scope: string;
  readonly title: string;
  readonly type: string;
  readonly competitionKey?: string;
  readonly teams: ReadonlyArray<{
    readonly teamId?: string;
    readonly clubId?: string;
    readonly teamName: string;
    readonly objectiveLabel?: string;
    readonly points: number;
  }>;
}

export interface AchievementTeamProgress {
  readonly teamId?: string;
  readonly clubId?: string;
  readonly teamName: string;
  readonly objectiveLabel?: string;
  readonly points?: number;
  readonly complete?: boolean;
  readonly won?: boolean;
  readonly adminOverride?: boolean;
  readonly adminOverrideUpdatedAt?: number;
  readonly earnedComplete?: boolean;
}

export interface AchievementProgressResponse {
  readonly achievement: {
    readonly title?: string;
    readonly completed?: number;
    readonly total?: number;
    readonly unlocked?: boolean;
    readonly teams: ReadonlyArray<AchievementTeamProgress>;
  };
}

export interface PredictorFixtureItem {
  readonly id: number;
  readonly homeTeam: string;
  readonly awayTeam: string;
  readonly kickoff: number;
  readonly finished: number | boolean;
  readonly actualHome: number | null;
  readonly actualAway: number | null;
  readonly home: number | null;
  readonly away: number | null;
  readonly points: number | null;
  readonly category: string | null;
  readonly submittedAt: number | null;
}

export interface PredictorStateResponse {
  readonly member: {
    readonly username: string;
    readonly league: string;
    readonly totalPoints: number;
  } | null;
  readonly seasons: ReadonlyArray<number>;
  readonly season?: number;
  readonly rounds: ReadonlyArray<{
    readonly id: number;
    readonly title: string | null;
    readonly starts_at: number | null;
  }>;
  readonly round?: number;
  readonly fixtures: ReadonlyArray<PredictorFixtureItem>;
}

export interface PredictorPreviewPayload {
  readonly token: string;
  readonly accountId: string;
  readonly username: string;
  readonly league: string;
  readonly season: number;
  readonly round: number;
  readonly fixtureId: number;
  readonly homeTeam: string;
  readonly awayTeam: string;
  readonly actual: { readonly home: number; readonly away: number } | null;
  readonly before: {
    readonly home: number;
    readonly away: number;
    readonly points: number | null;
    readonly category: string | null;
    readonly totalPoints: number;
  };
  readonly after: {
    readonly home: number;
    readonly away: number;
    readonly points: number | null;
    readonly category: string | null;
    readonly totalPoints: number;
  };
}

export interface UsernameRuleItem {
  readonly id: string;
  readonly fragment: string;
  readonly active: boolean;
  readonly version: number;
  readonly matchingAccounts: number;
  readonly createdAt: number;
  readonly updatedAt: number;
}

export interface AuditHistoryEntry {
  readonly id: string;
  readonly action: string;
  readonly targetType: string;
  readonly targetId: string;
  readonly reason: string;
  readonly before: unknown;
  readonly after: unknown;
  readonly createdAt: number;
  readonly actor: string;
}

export interface PushSettingsResponse {
  readonly configured: boolean;
  readonly publicKey: string | null;
}

export interface AuditHistoryResponse {
  readonly page: number;
  readonly hasMore: boolean;
  readonly entries: ReadonlyArray<AuditHistoryEntry>;
}

export interface PredictLeagueSummary {
  readonly id: string;
  readonly slug: string | null;
  readonly name: string;
  readonly member_count: number;
  readonly commissioner_id: string | null;
  readonly manager_role: string | null;
}

export interface PredictOutcomeOdd {
  readonly outcome: string;
  readonly decimalOdds: number;
  readonly points: number;
  readonly bookmakerName?: string;
}

export interface PredictFixtureItem {
  readonly fixture_id: number;
  readonly home_team_id: number;
  readonly home_team: string;
  readonly home_badge_url: string | null;
  readonly away_team_id: number;
  readonly away_team: string;
  readonly away_badge_url: string | null;
  readonly kickoff_time: number;
  readonly competition_name: string;
  readonly competition_country: string;
  readonly competition_round: string;
  readonly curated_order: number | null;
  readonly actual_home_score: number | null;
  readonly actual_away_score: number | null;
  readonly status: string;
  readonly live_elapsed: number | null;
  readonly result_fetched: number;
  readonly scoring_completed_at: number | null;
  readonly gameweek: number;
  readonly locked: number;
  readonly odds_bookmaker_name?: string | null;
  readonly difficulty_points?: {
    readonly home: number;
    readonly draw: number;
    readonly away: number;
  } | null;
  readonly outcome_odds?: ReadonlyArray<PredictOutcomeOdd>;
  readonly predicted_home_score?: number | null;
  readonly predicted_away_score?: number | null;
  readonly points?: number | null;
  readonly score_category?: string | null;
}

export interface PredictStandingRow {
  readonly user_id: string;
  readonly username: string;
  readonly discord_username: string | null;
  readonly manager_role: string | null;
  readonly discord_connected: number;
  readonly total_points: number;
  readonly correct_scores: number;
  readonly correct_results: number;
  readonly gameweeks_played: number;
  readonly joined_at: number;
}

export interface PredictGwStandingRow {
  readonly user_id: string;
  readonly username: string;
  readonly discord_username: string | null;
  readonly manager_role: string | null;
  readonly discord_connected: number;
  readonly points: number;
  readonly correct_scores: number;
  readonly joined_at: number;
}

export interface PredictMonthOption {
  readonly key: string;
  readonly label: string;
}

export interface PredictLeagueHubResponse {
  readonly league: {
    readonly id: string;
    readonly slug: string | null;
    readonly name: string;
    readonly code: string;
    readonly description: string | null;
    readonly commissionerId: string;
    readonly slateMode: string;
    readonly isPublic: boolean;
  };
  readonly isCommissioner: boolean;
  readonly isLeagueOwner: boolean;
  readonly canPickMatches: boolean;
  readonly season: number;
  readonly currentGameweek: number;
  readonly nextWeeklyGameweek: number;
  readonly selectedGameweek: number;
  readonly availableGameweeks: ReadonlyArray<number>;
  readonly roundLabels: Readonly<Record<string, string>>;
  readonly fixtures: ReadonlyArray<PredictFixtureItem>;
  readonly standings: ReadonlyArray<PredictStandingRow>;
  readonly gameweekStandings: ReadonlyArray<PredictGwStandingRow>;
  readonly availableMonths: ReadonlyArray<PredictMonthOption>;
  readonly gameweekComplete: boolean;
}

export interface PredictMonthlyStandingRow {
  readonly user_id: string;
  readonly username: string;
  readonly discord_username: string | null;
  readonly total_points?: number;
  readonly points?: number;
  readonly correct_scores?: number;
  readonly correct_results?: number;
}

export interface PredictMonthlyStandingsResponse {
  readonly selectedMonth: string;
  readonly monthlyStandings: ReadonlyArray<PredictMonthlyStandingRow>;
  readonly immutable: boolean;
}

export interface PredictMemberWeekScoresResponse {
  readonly account: { readonly id: string; readonly username: string };
  readonly selectedGameweek: number;
  readonly fixtures: ReadonlyArray<PredictFixtureItem>;
}

export interface PredictSlatePickerFixture {
  readonly fixtureId: number;
  readonly leagueId?: number;
  readonly kickoffTime: number;
  readonly homeTeam: string;
  readonly homeBadgeUrl: string | null;
  readonly awayTeam: string;
  readonly awayBadgeUrl: string | null;
  readonly competitionName: string;
  readonly competitionCountry: string;
  readonly competitionRound: string;
  readonly existingSelectionOnly?: boolean;
}

export interface PredictSlatePickerResponse {
  readonly gameweek: number;
  readonly maxPickCount: number;
  readonly window: {
    readonly start: string;
    readonly end: string;
    readonly friday: string;
    readonly monday: string;
  };
  readonly selectedFixtureIds: ReadonlyArray<number>;
  readonly fixtures: ReadonlyArray<PredictSlatePickerFixture>;
  readonly dataNotice?: string | null;
}

export interface AiFixtureMatch {
  readonly homeTeam: string;
  readonly awayTeam: string;
  readonly competitionName: string;
  readonly competitionCountry: string;
  readonly kickoffIso: string | null;
  readonly kickoffTime: number | null;
  readonly homeOdds: number | null;
  readonly drawOdds: number | null;
  readonly awayOdds: number | null;
  readonly points: {
    readonly home: number;
    readonly draw: number;
    readonly away: number;
  } | null;
  readonly bookmaker: string | null;
  readonly sourceUrl: string | null;
  readonly notes: string;
}

export interface AiLookupFixturesResponse {
  readonly summary: string;
  readonly matches: ReadonlyArray<AiFixtureMatch>;
  readonly checkedAt: number;
  readonly durationMs: number;
  readonly engine: string;
}

export interface AiFixtureResultSuggestion {
  readonly fixtureId: number;
  readonly homeScore: number | null;
  readonly awayScore: number | null;
  readonly status: "FT" | "AET" | "PEN" | "LIVE" | "NS" | "UNKNOWN";
  readonly confidence: "high" | "medium" | "low";
  readonly sourceName: string | null;
  readonly sourceUrl: string | null;
  readonly notes: string;
}

export interface AiLookupResultsResponse {
  readonly summary: string;
  readonly results: ReadonlyArray<AiFixtureResultSuggestion>;
  readonly checkedAt: number;
  readonly durationMs: number;
  readonly engine: string;
}

export interface CustomFixtureOddsInput {
  readonly home: number;
  readonly draw: number;
  readonly away: number;
  readonly bookmaker?: string | undefined;
}

export interface SaveCustomFixtureResponse {
  readonly saved: boolean;
  readonly fixtureId: number;
  readonly leagueId: string;
  readonly season: number;
  readonly gameweek: number;
  readonly difficultyPoints: {
    readonly home: number;
    readonly draw: number;
    readonly away: number;
  };
  readonly odds: CustomFixtureOddsInput | null;
}

export interface SettleFixtureResultResponse {
  readonly settled: boolean;
  readonly fixtureId: number;
  readonly homeScore: number;
  readonly awayScore: number;
  readonly status: string;
  readonly resultPoints: number | null;
  readonly exactPoints: number | null;
}

export interface OverrideFixtureResponse {
  readonly updated?: boolean;
  readonly deleted?: boolean;
  readonly fixtureId: number;
  readonly kickoffTime?: number;
}

interface RequestOptions {
  readonly method?: "GET" | "POST" | "PUT" | "PATCH" | "DELETE" | undefined;
  readonly searchParams?: Record<string, string> | undefined;
  readonly body?: unknown;
  readonly signal?: AbortSignal | undefined;
}

function isSameOriginBrowserPrimary(): boolean {
  if (
    typeof window === "undefined" ||
    window.desktopBridge !== undefined ||
    !window.location.origin.startsWith("http")
  ) {
    return false;
  }
  return new URL(resolvePrimaryEnvironmentHttpUrl("/")).origin === window.location.origin;
}

const LOCAL_BRIDGE_ORIGIN = "http://127.0.0.1:25680";
const LOCAL_BRIDGE_TOKEN = import.meta.env.VITE_TEAMS256_BRIDGE_TOKEN?.trim() ?? "";
let useLocalBridge = false;

function buildBridgeUrl(pathname: string, searchParams?: Record<string, string>): string {
  const url = new URL(pathname, LOCAL_BRIDGE_ORIGIN);
  if (searchParams) {
    url.search = new URLSearchParams(searchParams).toString();
  }
  return url.toString();
}

async function fetchLocalBridge(pathname: string, options?: RequestOptions): Promise<Response> {
  const headers = new Headers();
  if (options?.body !== undefined) {
    headers.set("Content-Type", "application/json");
  }
  if (LOCAL_BRIDGE_TOKEN.length > 0) {
    headers.set("X-Teams256-Bridge-Token", LOCAL_BRIDGE_TOKEN);
  }
  try {
    return await fetch(buildBridgeUrl(pathname, options?.searchParams), {
      method: options?.method ?? "GET",
      headers,
      credentials: "omit",
      ...(options?.body !== undefined ? { body: JSON.stringify(options.body) } : {}),
      ...(options?.signal ? { signal: options.signal } : {}),
    });
  } catch (cause) {
    if (options?.signal?.aborted) throw cause;
    throw new Error(
      "256teams local bridge is not running on 127.0.0.1:25680. Run scripts/teams256-bridge-start.vbs and retry.",
      { cause },
    );
  }
}

async function authenticatedFetch(pathname: string, options?: RequestOptions): Promise<Response> {
  if (useLocalBridge || pathname.startsWith("/api/256teams-admin/ai/")) {
    return fetchLocalBridge(pathname, options);
  }

  const url = resolvePrimaryEnvironmentHttpUrl(pathname, options?.searchParams);
  const headers = new Headers();
  if (options?.body !== undefined) {
    headers.set("Content-Type", "application/json");
  }
  const sameOrigin = isSameOriginBrowserPrimary();
  if (!sameOrigin) {
    const bearer = await readDesktopPrimaryBearerToken();
    if (bearer) {
      headers.set("Authorization", `Bearer ${bearer}`);
    }
  }
  const response = await fetch(url, {
    method: options?.method ?? "GET",
    headers,
    credentials: sameOrigin ? "include" : "omit",
    ...(options?.body !== undefined ? { body: JSON.stringify(options.body) } : {}),
    ...(options?.signal ? { signal: options.signal } : {}),
  });

  // When loaded as a Custom Frontend inside stock T3 Code Nightly, unknown GET /api/* paths fall
  // through to the SPA HTML fallback (200 text/html) and POST paths return 404.
  const responseContentType = (response.headers.get("content-type") ?? "").toLowerCase();
  const isStockServerMissingRoute =
    responseContentType.includes("text/html") ||
    (response.status === 404 && !responseContentType.includes("application/json"));
  if (isStockServerMissingRoute) {
    useLocalBridge = true;
    return fetchLocalBridge(pathname, options);
  }
  return response;
}

async function requestJson<T>(pathname: string, options?: RequestOptions): Promise<T> {
  const response = await authenticatedFetch(pathname, options);
  const text = await response.text();
  let parsed: unknown = null;
  if (text.length > 0) {
    try {
      parsed = JSON.parse(text);
    } catch {
      parsed = null;
    }
  }
  if (!response.ok) {
    const errorMessage =
      parsed !== null &&
      typeof parsed === "object" &&
      "error" in parsed &&
      typeof (parsed as { error?: unknown }).error === "string"
        ? (parsed as { error: string }).error
        : `Request failed (HTTP ${response.status}).`;
    throw new Error(errorMessage);
  }
  return parsed as T;
}

export function newCommandId(): string {
  return randomUUID();
}

export function achievementTeamKey(team: {
  readonly teamId?: string;
  readonly clubId?: string;
  readonly teamName: string;
}): string {
  return team.teamId || team.clubId || team.teamName;
}

export function formatRelativeTime(timestamp: number | null | undefined): string {
  if (!timestamp) return "-";
  const diffMs = Date.now() - timestamp;
  const absSeconds = Math.floor(Math.abs(diffMs) / 1000);
  if (absSeconds < 60) return diffMs >= 0 ? "just now" : "in <1m";
  const absMinutes = Math.floor(absSeconds / 60);
  if (absMinutes < 60) return diffMs >= 0 ? `${absMinutes}m ago` : `in ${absMinutes}m`;
  const absHours = Math.floor(absMinutes / 60);
  if (absHours < 24) return diffMs >= 0 ? `${absHours}h ago` : `in ${absHours}h`;
  const absDays = Math.floor(absHours / 24);
  if (absDays < 30) return diffMs >= 0 ? `${absDays}d ago` : `in ${absDays}d`;
  return new Date(timestamp).toLocaleDateString();
}

export function formatShortDateTime(timestamp: number | null | undefined): string {
  if (!timestamp) return "-";
  return new Date(timestamp).toLocaleString(undefined, {
    month: "short",
    day: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  });
}

export function formatCompactNumber(value: number | null | undefined): string {
  if (value === null || value === undefined || !Number.isFinite(value)) return "0";
  return value.toLocaleString();
}

export const teamsAdminClient = {
  getAuthStatus: (signal?: AbortSignal) =>
    requestJson<TeamsAdminAuthStatus>("/api/256teams-admin/auth/status", { signal }),

  loginWithPassword: (input: {
    readonly identifier: string;
    readonly password: string;
    readonly baseUrl?: string | undefined;
  }) =>
    requestJson<TeamsAdminAuthStatus>("/api/256teams-admin/auth/login", {
      method: "POST",
      body: input,
    }),

  saveSessionToken: (input: { readonly token: string; readonly baseUrl?: string | undefined }) =>
    requestJson<TeamsAdminAuthStatus>("/api/256teams-admin/auth/session", {
      method: "POST",
      body: input,
    }),

  logout: () =>
    requestJson<{ readonly authenticated: boolean }>("/api/256teams-admin/auth/logout", {
      method: "POST",
    }),

  getOverview: (signal?: AbortSignal) =>
    requestJson<DashboardOverviewResponse>("/api/256teams-admin/proxy/overview", { signal }),

  getPushSettings: (signal?: AbortSignal) =>
    requestJson<PushSettingsResponse>("/api/256teams-admin/proxy/push", { signal }),

  listFeedback: (
    params: {
      readonly status: FeedbackFilterStatus;
      readonly category?: string | undefined;
      readonly q?: string | undefined;
      readonly page?: number | undefined;
    },
    signal?: AbortSignal,
  ) => {
    const searchParams: Record<string, string> = {
      status: params.status,
      page: String(params.page ?? 1),
    };
    if (params.category) searchParams.category = params.category;
    if (params.q?.trim()) searchParams.q = params.q.trim();
    return requestJson<FeedbackListResponse>("/api/256teams-admin/proxy/feedback", {
      searchParams,
      signal,
    });
  },

  getFeedback: (id: string, signal?: AbortSignal) =>
    requestJson<{ readonly report: FeedbackReport }>(`/api/256teams-admin/proxy/feedback/${id}`, {
      signal,
    }),

  fetchFeedbackScreenshotBlob: async (id: string, signal?: AbortSignal): Promise<Blob> => {
    const response = await authenticatedFetch(
      `/api/256teams-admin/proxy/feedback/${id}/screenshot`,
      { signal },
    );
    if (!response.ok) {
      throw new Error(`Screenshot unavailable (HTTP ${response.status}).`);
    }
    return response.blob();
  },

  updateFeedback: (
    id: string,
    body: {
      readonly status: FeedbackStatus;
      readonly priority: FeedbackPriority;
      readonly internalNote: string;
      readonly notify: boolean;
      readonly resolutionType?: FeedbackResolutionType | undefined;
      readonly message?: string | undefined;
      readonly version: number;
      readonly commandId: string;
      readonly reason: string;
    },
  ) =>
    requestJson<{ readonly report: FeedbackReport }>(`/api/256teams-admin/proxy/feedback/${id}`, {
      method: "POST",
      body,
    }),

  listAccounts: (
    params: { readonly q?: string | undefined; readonly page?: number | undefined },
    signal?: AbortSignal,
  ) => {
    const searchParams: Record<string, string> = { page: String(params.page ?? 1) };
    if (params.q?.trim()) searchParams.q = params.q.trim();
    return requestJson<AdminAccountListResponse>("/api/256teams-admin/proxy/accounts", {
      searchParams,
      signal,
    });
  },

  getAccount: (id: string, signal?: AbortSignal) =>
    requestJson<{ readonly account: AdminAccountDetail }>(
      `/api/256teams-admin/proxy/accounts/${id}`,
      { signal },
    ),

  adjustBalance: (
    accountId: string,
    body: {
      readonly currency: "coins" | "gems" | "club_money";
      readonly delta: number;
      readonly expectedBalance: number;
      readonly expectedVersion: number | null;
      readonly commandId: string;
      readonly reason: string;
    },
  ) =>
    requestJson<{ readonly account: AdminAccountDetail }>(
      `/api/256teams-admin/proxy/accounts/${accountId}/balances`,
      { method: "POST", body },
    ),

  adjustMembership: (
    accountId: string,
    body: {
      readonly operation: "grant" | "revoke";
      readonly plan?: "adfree" | "plus" | undefined;
      readonly duration?: "30" | "90" | "365" | "lifetime" | "custom" | undefined;
      readonly expiresAt?: number | undefined;
      readonly expectedVersion: number;
      readonly commandId: string;
      readonly reason: string;
    },
  ) =>
    requestJson<{ readonly account: AdminAccountDetail }>(
      `/api/256teams-admin/proxy/accounts/${accountId}/membership`,
      { method: "POST", body },
    ),

  adjustModeration: (
    accountId: string,
    body: {
      readonly operation: "ban" | "unban" | "require_rename" | "cancel_rename";
      readonly confirmBan?: boolean | undefined;
      readonly message?: string | undefined;
      readonly expectedVersion: number;
      readonly expectedUsername: string;
      readonly commandId: string;
      readonly reason: string;
    },
  ) =>
    requestJson<{ readonly account: AdminAccountDetail }>(
      `/api/256teams-admin/proxy/accounts/${accountId}/moderation`,
      { method: "POST", body },
    ),

  listAccountCards: (
    accountId: string,
    params: {
      readonly type: string;
      readonly q?: string | undefined;
      readonly page?: number | undefined;
    },
    signal?: AbortSignal,
  ) => {
    const searchParams: Record<string, string> = {
      type: params.type,
      page: String(params.page ?? 1),
    };
    if (params.q?.trim()) searchParams.q = params.q.trim();
    return requestJson<AdminCardCatalogueResponse>(
      `/api/256teams-admin/proxy/accounts/${accountId}/cards`,
      { searchParams, signal },
    );
  },

  giftCard: (
    accountId: string,
    body: {
      readonly editionId: string;
      readonly quantity: number;
      readonly expectedVersion: number;
      readonly commandId: string;
      readonly reason: string;
    },
  ) =>
    requestJson<{ readonly account: AdminAccountDetail }>(
      `/api/256teams-admin/proxy/accounts/${accountId}/cards`,
      { method: "POST", body },
    ),

  loanCard: (
    accountId: string,
    body: {
      readonly editionId: string;
      readonly quantity: number;
      readonly delivery: "loan";
      readonly durationDays: number;
      readonly expectedVersion: number;
      readonly commandId: string;
      readonly reason: string;
    },
  ) =>
    requestJson<{ readonly account: AdminAccountDetail }>(
      `/api/256teams-admin/proxy/accounts/${accountId}/card-loans`,
      { method: "POST", body },
    ),

  listAchievementGroups: (signal?: AbortSignal) =>
    requestJson<{ readonly groups: ReadonlyArray<AchievementGroupSummary> }>(
      "/api/256teams-admin/proxy/achievements",
      { signal },
    ),

  getAccountAchievements: (accountId: string, scope: string, signal?: AbortSignal) =>
    requestJson<AchievementProgressResponse>(
      `/api/256teams-admin/proxy/accounts/${accountId}/achievements`,
      { searchParams: { scope }, signal },
    ),

  adjustAchievement: (
    accountId: string,
    body: {
      readonly scope: string;
      readonly teamKey: string;
      readonly operation: "grant" | "revoke" | "restore";
      readonly expectedUpdatedAt: number;
      readonly commandId: string;
      readonly reason: string;
    },
  ) =>
    requestJson<AchievementProgressResponse>(
      `/api/256teams-admin/proxy/accounts/${accountId}/achievements`,
      { method: "POST", body },
    ),

  getPredictorState: (
    accountId: string,
    params?: { readonly season?: number | undefined; readonly round?: number | undefined },
    signal?: AbortSignal,
  ) => {
    const searchParams: Record<string, string> = {};
    if (params?.season !== undefined) searchParams.season = String(params.season);
    if (params?.round !== undefined) searchParams.round = String(params.round);
    return requestJson<PredictorStateResponse>(
      `/api/256teams-admin/proxy/accounts/${accountId}/predictor`,
      { searchParams, signal },
    );
  },

  previewPrediction: (
    accountId: string,
    body: {
      readonly operation: "preview";
      readonly season: number;
      readonly round: number;
      readonly fixtureId: number;
      readonly homeScore: number;
      readonly awayScore: number;
    },
  ) =>
    requestJson<{ readonly preview: PredictorPreviewPayload }>(
      `/api/256teams-admin/proxy/accounts/${accountId}/predictor`,
      { method: "POST", body },
    ),

  savePrediction: (
    accountId: string,
    body: {
      readonly operation: "save";
      readonly season: number;
      readonly round: number;
      readonly fixtureId: number;
      readonly homeScore: number;
      readonly awayScore: number;
      readonly confirm: true;
      readonly expectedToken: string;
      readonly commandId: string;
      readonly reason: string;
    },
  ) =>
    requestJson<{ readonly saved: boolean }>(
      `/api/256teams-admin/proxy/accounts/${accountId}/predictor`,
      { method: "POST", body },
    ),

  listUsernameRules: (signal?: AbortSignal) =>
    requestJson<{ readonly rules: ReadonlyArray<UsernameRuleItem> }>(
      "/api/256teams-admin/proxy/username-rules",
      { signal },
    ),

  adjustUsernameRule: (body: {
    readonly operation: "block" | "unblock";
    readonly fragment: string;
    readonly expectedVersion: number;
    readonly commandId: string;
    readonly reason: string;
  }) =>
    requestJson<{ readonly rules: ReadonlyArray<UsernameRuleItem> }>(
      "/api/256teams-admin/proxy/username-rules",
      { method: "POST", body },
    ),

  listHistory: (
    params: { readonly target?: string | undefined; readonly page?: number | undefined },
    signal?: AbortSignal,
  ) => {
    const searchParams: Record<string, string> = { page: String(params.page ?? 1) };
    if (params.target?.trim()) searchParams.target = params.target.trim();
    return requestJson<AuditHistoryResponse>("/api/256teams-admin/proxy/history", {
      searchParams,
      signal,
    });
  },

  getPredictProfile: (signal?: AbortSignal) =>
    requestJson<{ readonly leagues: ReadonlyArray<PredictLeagueSummary> }>(
      "/api/256teams-admin/predict/profile",
      { signal },
    ),

  getPredictLeagueHub: (leagueId: string, gameweek?: number, signal?: AbortSignal) => {
    const searchParams: Record<string, string> = {};
    if (gameweek !== undefined) searchParams.gameweek = String(gameweek);
    return requestJson<PredictLeagueHubResponse>(
      `/api/256teams-admin/predict/leagues/${leagueId}`,
      { searchParams, signal },
    );
  },

  getPredictMonthlyStandings: (leagueId: string, month: string, signal?: AbortSignal) =>
    requestJson<PredictMonthlyStandingsResponse>(
      `/api/256teams-admin/predict/leagues/${leagueId}/monthly-standings`,
      { searchParams: { month }, signal },
    ),

  getPredictMemberWeekScores: (
    leagueId: string,
    gameweek: number,
    memberId: string,
    signal?: AbortSignal,
  ) =>
    requestJson<PredictMemberWeekScoresResponse>(
      `/api/256teams-admin/predict/leagues/${leagueId}/weeks/${gameweek}/members/${memberId}/scores`,
      { signal },
    ),

  getPredictSlateFixtures: (leagueId: string, gameweek: number, signal?: AbortSignal) =>
    requestJson<PredictSlatePickerResponse>("/api/256teams-admin/predict/slates/fixtures", {
      searchParams: { leagueId, gameweek: String(gameweek) },
      signal,
    }),

  publishPredictSlate: (body: {
    readonly leagueId: string;
    readonly gameweek: number;
    readonly title?: string;
    readonly fixtureIds: ReadonlyArray<number>;
  }) =>
    requestJson<{ readonly ok?: boolean; readonly gameweek?: number }>(
      "/api/256teams-admin/predict/slates",
      { method: "POST", body },
    ),

  removePredictMember: (leagueId: string, memberId: string) =>
    requestJson<{ readonly removed?: boolean }>(
      `/api/256teams-admin/predict/leagues/${leagueId}/members/${memberId}`,
      { method: "DELETE" },
    ),

  aiLookupFixtures: (
    body: {
      readonly query: string;
      readonly roundLabel?: string | undefined;
      readonly maxMatches?: number | undefined;
    },
    signal?: AbortSignal,
  ) =>
    requestJson<AiLookupFixturesResponse>("/api/256teams-admin/ai/lookup-fixtures", {
      method: "POST",
      body,
      signal,
    }),

  aiLookupResults: (
    body: {
      readonly fixtures: ReadonlyArray<{
        readonly fixtureId: number;
        readonly homeTeam: string;
        readonly awayTeam: string;
        readonly competitionName?: string | undefined;
        readonly kickoffTime?: number | undefined;
      }>;
    },
    signal?: AbortSignal,
  ) =>
    requestJson<AiLookupResultsResponse>("/api/256teams-admin/ai/lookup-results", {
      method: "POST",
      body,
      signal,
    }),

  saveCustomFixture: (body: {
    readonly leagueId?: string | undefined;
    readonly season?: number | undefined;
    readonly gameweek: number;
    readonly fixtureId?: number | undefined;
    readonly homeTeam: string;
    readonly awayTeam: string;
    readonly competitionName: string;
    readonly competitionCountry?: string | undefined;
    readonly homeBadgeUrl?: string | null | undefined;
    readonly awayBadgeUrl?: string | null | undefined;
    readonly kickoffTime: number;
    readonly title?: string | undefined;
    readonly odds?: CustomFixtureOddsInput | null | undefined;
    readonly commandId: string;
    readonly reason?: string | undefined;
  }) =>
    requestJson<SaveCustomFixtureResponse>("/api/256teams-admin/proxy/predictor/custom-fixtures", {
      method: "POST",
      body,
    }),

  settleFixtureResult: (
    fixtureId: number,
    body: {
      readonly homeScore: number;
      readonly awayScore: number;
      readonly status?: "FT" | "AET" | "PEN" | undefined;
      readonly commandId: string;
      readonly reason?: string | undefined;
    },
  ) =>
    requestJson<SettleFixtureResultResponse>(
      `/api/256teams-admin/proxy/predictor/custom-fixtures/${fixtureId}/result`,
      { method: "POST", body },
    ),

  overrideFixture: (
    fixtureId: number,
    body: {
      readonly operation?: "update" | "delete" | undefined;
      readonly kickoffTime?: number | undefined;
      readonly lockAction?: "lock" | "unlock" | undefined;
      readonly homeTeam?: string | undefined;
      readonly awayTeam?: string | undefined;
      readonly competitionName?: string | undefined;
      readonly odds?: CustomFixtureOddsInput | null | undefined;
      readonly commandId: string;
      readonly reason?: string | undefined;
    },
  ) =>
    requestJson<OverrideFixtureResponse>(
      `/api/256teams-admin/proxy/predictor/custom-fixtures/${fixtureId}/override`,
      { method: "POST", body },
    ),
};
