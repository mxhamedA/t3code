import { scopeProjectRef } from "@t3tools/client-runtime/environment";
import { useNavigate } from "@tanstack/react-router";
import { msg, T, useGT, useMessages } from "gt-react";
import {
  AlertTriangleIcon,
  ArrowDownIcon,
  ArrowUpIcon,
  CalendarPlusIcon,
  CheckCircle2Icon,
  CopyIcon,
  ExternalLinkIcon,
  LockIcon,
  MessageSquarePlusIcon,
  RefreshCwIcon,
  SendIcon,
  SlidersHorizontalIcon,
  SearchIcon,
  Trash2Icon,
  TrophyIcon,
  UserIcon,
  XIcon,
} from "lucide-react";
import { type FormEvent, useEffect, useState } from "react";

import { useComposerDraftStore } from "~/composerDraftStore";
import { useNewThreadHandler } from "~/hooks/useHandleNewThread";
import { useProjects } from "~/state/entities";
import { Badge } from "~/components/ui/badge";
import { Button } from "~/components/ui/button";
import { Input } from "~/components/ui/input";
import {
  Select,
  SelectItem,
  SelectPopup,
  SelectTrigger,
  SelectValue,
} from "~/components/ui/select";
import { Spinner } from "~/components/ui/spinner";
import { toastManager } from "~/components/ui/toast";

import {
  type AiFixtureResultSuggestion,
  formatCompactNumber,
  formatShortDateTime,
  newCommandId,
  type PredictFixtureItem,
  type PredictGwStandingRow,
  type PredictLeagueHubResponse,
  type PredictLeagueSummary,
  type PredictMemberWeekScoresResponse,
  type PredictMonthlyStandingRow,
  type PredictorPreviewPayload,
  type PredictSlatePickerFixture,
  type PredictSlatePickerResponse,
  type PredictStandingRow,
  teamsAdminClient,
} from "./teamsAdminClient";
import {
  isCustomPredictorFixture,
  PredictorCustomAiPanel,
  PredictorFixtureInlineControls,
} from "./TeamsAdminPredictorCustomPanel";
import {
  DEFAULT_256TEAMS_REPO,
  find256TeamsProject,
  resolveLaunchModelSelection,
  useTeamsAdminLaunchProvider,
} from "./teamsAdminLaunch";

const DEFAULT_LEAGUE_ID = "amenyah-predictor-league";
const TWO_HOURS_MS = 2 * 60 * 60 * 1000;
const THREE_HOURS_MS = 3 * 60 * 60 * 1000;

interface TeamsAdminPredictorViewProps {
  readonly compact: boolean;
  readonly onOpenPlayer: (accountId: string) => void;
  readonly onOpenFeedback: () => void;
}

type PredictorSubTab = "fixtures" | "standings" | "slate" | "custom";
type StandingsScope = "overall" | "gameweek" | "monthly";

const SUB_TABS = [
  { id: "fixtures" as const, label: msg("Fixtures & Health") },
  { id: "standings" as const, label: msg("Standings & Corrections") },
  { id: "slate" as const, label: msg("Slate Builder") },
  { id: "custom" as const, label: msg("Custom & AI") },
] as const;

interface FixtureAnomaly {
  readonly fixture: PredictFixtureItem;
  readonly kind: "unscored_ft" | "stuck_locked" | "missing_odds";
  readonly statusCode: string;
  readonly hoursElapsed: number;
}

function formatRoundLabel(gw: number, roundLabels: Readonly<Record<string, string>>): string {
  const custom = roundLabels[String(gw)];
  if (custom) return custom;
  return gw >= 100 ? `UCL R${gw - 100}` : `GW ${gw}`;
}

function detectFixtureAnomalies(
  fixtures: ReadonlyArray<PredictFixtureItem>,
  nowMs: number,
): ReadonlyArray<FixtureAnomaly> {
  const issues: Array<FixtureAnomaly> = [];
  for (const fixture of fixtures) {
    const status = fixture.status.toUpperCase();
    const finishedStatus =
      status === "FT" || status === "AET" || status === "PEN" || fixture.result_fetched === 1;
    const elapsedSinceKickoff = nowMs - fixture.kickoff_time;

    if (finishedStatus && !fixture.scoring_completed_at && elapsedSinceKickoff > TWO_HOURS_MS) {
      issues.push({
        fixture,
        kind: "unscored_ft",
        statusCode: status || "FT",
        hoursElapsed: Math.max(1, Math.round(elapsedSinceKickoff / 3_600_000)),
      });
    } else if (
      !finishedStatus &&
      fixture.locked === 1 &&
      elapsedSinceKickoff > THREE_HOURS_MS &&
      status !== "PST" &&
      status !== "CANC" &&
      status !== "ABD"
    ) {
      issues.push({
        fixture,
        kind: "stuck_locked",
        statusCode: status || "LOCKED",
        hoursElapsed: Math.max(1, Math.round(elapsedSinceKickoff / 3_600_000)),
      });
    }

    if (!finishedStatus && (!fixture.outcome_odds || fixture.outcome_odds.length === 0)) {
      issues.push({
        fixture,
        kind: "missing_odds",
        statusCode: status || "NS",
        hoursElapsed: 0,
      });
    }
  }
  return issues;
}

type FixtureStatusKind =
  | "scored"
  | "pending_pts"
  | "live_elapsed"
  | "live"
  | "stuck_locked"
  | "locked"
  | "scheduled";

function classifyFixtureStatus(
  fixture: PredictFixtureItem,
  nowMs: number,
): {
  readonly kind: FixtureStatusKind;
  readonly code: string;
  readonly variant: "success" | "warning" | "info" | "error" | "outline";
} {
  const status = fixture.status.toUpperCase();
  if (fixture.scoring_completed_at) {
    return { kind: "scored", code: status || "FT", variant: "success" };
  }
  if (status === "FT" || status === "AET" || status === "PEN") {
    return { kind: "pending_pts", code: status, variant: "warning" };
  }
  if (status === "1H" || status === "2H" || status === "HT" || status === "ET" || status === "P") {
    if (fixture.live_elapsed) {
      return { kind: "live_elapsed", code: String(fixture.live_elapsed), variant: "info" };
    }
    return { kind: "live", code: status, variant: "info" };
  }
  if (fixture.locked === 1 && nowMs - fixture.kickoff_time > THREE_HOURS_MS) {
    return { kind: "stuck_locked", code: status || "?", variant: "error" };
  }
  if (fixture.locked === 1) {
    return { kind: "locked", code: status || "LOCKED", variant: "warning" };
  }
  return { kind: "scheduled", code: status || "NS", variant: "outline" };
}

function buildFixtureDebugPrompt(
  leagueSlug: string,
  leagueName: string,
  gameweek: number,
  fixtures: ReadonlyArray<PredictFixtureItem>,
  anomalies?: ReadonlyArray<FixtureAnomaly>,
): string {
  const anomalyLines =
    anomalies && anomalies.length > 0
      ? anomalies.map((item) => {
          const reason =
            item.kind === "unscored_ft"
              ? `unscored_ft status=${item.statusCode}`
              : item.kind === "stuck_locked"
                ? `stuck_locked elapsed_hours=${item.hoursElapsed} status=${item.statusCode}`
                : "missing_odds";
          return `- anomaly #${item.fixture.fixture_id} (${item.fixture.home_team} vs ${item.fixture.away_team}): ${reason}`;
        })
      : [];
  const lines = [
    `Investigate and fix this Predictor issue in ${leagueName} (${leagueSlug}, GW ${gameweek}).`,
    ...(anomalyLines.length > 0 ? ["", ...anomalyLines] : []),
    "",
    ...fixtures.map(
      (fixture) =>
        `- Fixture #${fixture.fixture_id}: ${fixture.home_team} vs ${fixture.away_team} (${fixture.competition_name}) | kickoff=${new Date(fixture.kickoff_time).toISOString()} | status=${fixture.status} | locked=${fixture.locked} | result_fetched=${fixture.result_fetched} | scoring_completed_at=${fixture.scoring_completed_at ?? "null"} | score=${fixture.actual_home_score ?? "-"}-${fixture.actual_away_score ?? "-"}`,
    ),
    "",
    "Tip: you have the read-only `teams256-admin` MCP tools (`teams256_predictor_league`, `teams256_predictor_member_week`, `teams256_list_feedback`) to inspect live standings, member picks, and related player reports.",
  ];
  return lines.join("\n");
}

function buildDiscordLeaderboardText(
  leagueName: string,
  scopeLabel: string,
  rows: ReadonlyArray<{
    readonly username: string;
    readonly discord: string | null;
    readonly points: number;
    readonly exacts: number;
  }>,
): string {
  const header = `**${leagueName} - ${scopeLabel} Top ${Math.min(rows.length, 15)}**`;
  const medals = ["1.", "2.", "3."];
  const lines = rows.slice(0, 15).map((row, idx) => {
    const rank = medals[idx] ?? `${idx + 1}.`;
    const handle = row.discord ? `${row.username} (@${row.discord})` : row.username;
    return `${rank} **${handle}** · ${row.points} pts (${row.exacts} exact)`;
  });
  return [header, "", ...lines].join("\n");
}

interface ProfileFetchState {
  readonly loaded: boolean;
  readonly leagues: ReadonlyArray<PredictLeagueSummary>;
}

interface HubFetchState {
  readonly key: string;
  readonly data: PredictLeagueHubResponse | null;
  readonly fetchedAt: number;
  readonly error: string | null;
}

interface MonthlyFetchState {
  readonly key: string;
  readonly rows: ReadonlyArray<PredictMonthlyStandingRow>;
  readonly error: string | null;
}

export function TeamsAdminPredictorView(props: TeamsAdminPredictorViewProps) {
  const gt = useGT();
  const messages = useMessages();
  const navigate = useNavigate();
  const projects = useProjects();
  const handleNewThread = useNewThreadHandler();
  const launchProvider = useTeamsAdminLaunchProvider();

  const [subTab, setSubTab] = useState<PredictorSubTab>("fixtures");
  const [leagueId, setLeagueId] = useState<string>(DEFAULT_LEAGUE_ID);
  const [requestedGw, setRequestedGw] = useState<number | undefined>(undefined);
  const [refreshTick, setRefreshTick] = useState(1);
  const [launchingThread, setLaunchingThread] = useState(false);
  const [editingFixtureId, setEditingFixtureId] = useState<number | null>(null);
  const [checkingAiResults, setCheckingAiResults] = useState(false);
  const [aiResultsSummary, setAiResultsSummary] = useState<string | null>(null);
  const [aiResultsError, setAiResultsError] = useState<string | null>(null);
  const [aiSuggestions, setAiSuggestions] = useState<
    Readonly<Record<number, AiFixtureResultSuggestion>>
  >({});

  const [profileState, setProfileState] = useState<ProfileFetchState>({
    loaded: false,
    leagues: [],
  });
  const [hubState, setHubState] = useState<HubFetchState>({
    key: "",
    data: null,
    fetchedAt: 0,
    error: null,
  });

  // Standings state
  const [standingsScope, setStandingsScope] = useState<StandingsScope>("overall");
  const [selectedMonth, setSelectedMonth] = useState<string>("");
  const [memberSearch, setMemberSearch] = useState("");
  const [inspectedMember, setInspectedMember] = useState<{
    readonly id: string;
    readonly username: string;
    readonly discord: string | null;
  } | null>(null);
  const [monthlyState, setMonthlyState] = useState<MonthlyFetchState>({
    key: "",
    rows: [],
    error: null,
  });

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- loads commissioner's predictor leagues once on mount
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .getPredictProfile(controller.signal)
      .then((res) => setProfileState({ loaded: true, leagues: res.leagues }))
      .catch(() => {
        if (!controller.signal.aborted) setProfileState({ loaded: true, leagues: [] });
      });
    return () => controller.abort();
  }, []);

  const hubKey = `${leagueId}\0${requestedGw ?? "current"}\0${refreshTick}`;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- fetches selected league hub and gameweek fixtures/standings
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .getPredictLeagueHub(leagueId, requestedGw, controller.signal)
      .then((data) => setHubState({ key: hubKey, data, fetchedAt: Date.now(), error: null }))
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setHubState((current) => ({
          key: hubKey,
          data: current.data,
          fetchedAt: current.fetchedAt,
          error: cause instanceof Error ? cause.message : gt`Could not load predictor league.`,
        }));
      });
    return () => controller.abort();
  }, [leagueId, requestedGw, hubKey, gt]);

  const hubLoading = hubState.key !== hubKey;
  const hub = hubState.data;
  const hubError = hubState.key === hubKey ? hubState.error : null;

  const activeMonth =
    selectedMonth || (hub?.availableMonths[hub.availableMonths.length - 1]?.key ?? "");
  const monthlyKey =
    standingsScope === "monthly" && activeMonth
      ? `${leagueId}\0${activeMonth}\0${refreshTick}`
      : null;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- loads monthly standings only when Monthly tab is active
  useEffect(() => {
    if (!monthlyKey || !activeMonth) return;
    const controller = new AbortController();
    void teamsAdminClient
      .getPredictMonthlyStandings(leagueId, activeMonth, controller.signal)
      .then((res) => setMonthlyState({ key: monthlyKey, rows: res.monthlyStandings, error: null }))
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setMonthlyState({
          key: monthlyKey,
          rows: [],
          error: cause instanceof Error ? cause.message : gt`Could not load monthly standings.`,
        });
      });
    return () => controller.abort();
  }, [leagueId, activeMonth, monthlyKey, gt]);

  async function launchPredictorThread(prompt: string, titleNotice: string) {
    const matchingProject = find256TeamsProject(projects);
    if (!matchingProject) {
      const params = new URLSearchParams({ prompt, repo: DEFAULT_256TEAMS_REPO });
      void navigate({ href: `/new?${params.toString()}` });
      return;
    }

    setLaunchingThread(true);
    const opened = await handleNewThread(
      scopeProjectRef(matchingProject.environmentId, matchingProject.id),
    ).catch(() => null);
    if (!opened) {
      setLaunchingThread(false);
      const params = new URLSearchParams({ prompt, repo: DEFAULT_256TEAMS_REPO });
      void navigate({ href: `/new?${params.toString()}` });
      return;
    }

    const draftStore = useComposerDraftStore.getState();
    draftStore.setPrompt(opened.draftId, prompt);
    const modelSelection = resolveLaunchModelSelection(
      matchingProject.environmentId,
      launchProvider,
    );
    if (modelSelection) {
      draftStore.setModelSelection(opened.draftId, modelSelection, { explicit: true });
    }
    setLaunchingThread(false);
    toastManager.add({
      type: "info",
      title: titleNotice,
      description: gt`Opened draft in ${matchingProject.title}.`,
    });
  }

  const nowMs = hubState.fetchedAt;
  const anomalies = hub ? detectFixtureAnomalies(hub.fixtures, nowMs) : [];
  const criticalAnomalies = anomalies.filter((item) => item.kind !== "missing_odds");
  const unfinishedFixtures = (hub?.fixtures ?? []).filter(
    (fixture) => fixture.result_fetched === 0,
  );

  async function handleAiCheckScores() {
    if (unfinishedFixtures.length === 0) return;
    setCheckingAiResults(true);
    setAiResultsError(null);
    setAiResultsSummary(null);
    const prioritized = [...unfinishedFixtures]
      .toSorted((left, right) => {
        const leftCustom = isCustomPredictorFixture(left.fixture_id) ? 0 : 1;
        const rightCustom = isCustomPredictorFixture(right.fixture_id) ? 0 : 1;
        if (leftCustom !== rightCustom) return leftCustom - rightCustom;
        return left.kickoff_time - right.kickoff_time;
      })
      .slice(0, 10);
    try {
      const response = await teamsAdminClient.aiLookupResults({
        fixtures: prioritized.map((fixture) => ({
          fixtureId: fixture.fixture_id,
          homeTeam: fixture.home_team,
          awayTeam: fixture.away_team,
          competitionName: fixture.competition_name,
          kickoffTime: fixture.kickoff_time,
        })),
      });
      const mapped: Record<number, AiFixtureResultSuggestion> = {};
      for (const item of response.results) {
        mapped[item.fixtureId] = item;
      }
      setAiSuggestions(mapped);
      setAiResultsSummary(response.summary);
      const firstReady = response.results.find(
        (item) =>
          (item.status === "FT" || item.status === "AET" || item.status === "PEN") &&
          item.homeScore !== null &&
          item.awayScore !== null,
      );
      if (firstReady) {
        setEditingFixtureId(firstReady.fixtureId);
      }
    } catch (cause) {
      setAiResultsError(cause instanceof Error ? cause.message : gt`Could not check live scores.`);
    }
    setCheckingAiResults(false);
  }

  const searchLower = memberSearch.trim().toLowerCase();
  const filteredOverall: ReadonlyArray<PredictStandingRow> = (hub?.standings ?? []).filter(
    (row) =>
      !searchLower ||
      row.username.toLowerCase().includes(searchLower) ||
      (row.discord_username ?? "").toLowerCase().includes(searchLower),
  );
  const filteredGw: ReadonlyArray<PredictGwStandingRow> = (hub?.gameweekStandings ?? []).filter(
    (row) =>
      !searchLower ||
      row.username.toLowerCase().includes(searchLower) ||
      (row.discord_username ?? "").toLowerCase().includes(searchLower),
  );
  const filteredMonthly: ReadonlyArray<PredictMonthlyStandingRow> = monthlyState.rows.filter(
    (row) =>
      !searchLower ||
      row.username.toLowerCase().includes(searchLower) ||
      (row.discord_username ?? "").toLowerCase().includes(searchLower),
  );

  async function handleCopyDiscordBoard() {
    if (!hub) return;
    const scopeLabel =
      standingsScope === "overall"
        ? `Season ${hub.season} Overall`
        : standingsScope === "gameweek"
          ? formatRoundLabel(hub.selectedGameweek, hub.roundLabels)
          : (hub.availableMonths.find((m) => m.key === activeMonth)?.label ?? activeMonth);

    const normalizedRows =
      standingsScope === "overall"
        ? filteredOverall.map((row) => ({
            username: row.username,
            discord: row.discord_username,
            points: row.total_points,
            exacts: row.correct_scores,
          }))
        : standingsScope === "gameweek"
          ? filteredGw.map((row) => ({
              username: row.username,
              discord: row.discord_username,
              points: row.points,
              exacts: row.correct_scores,
            }))
          : filteredMonthly.map((row) => ({
              username: row.username,
              discord: row.discord_username,
              points: row.total_points ?? row.points ?? 0,
              exacts: row.correct_scores ?? 0,
            }));

    const text = buildDiscordLeaderboardText(hub.league.name, scopeLabel, normalizedRows);
    try {
      await navigator.clipboard.writeText(text);
      toastManager.add({
        type: "success",
        title: gt`Discord leaderboard copied`,
        description: gt`Top ${Math.min(normalizedRows.length, 15)} ready to paste into Discord.`,
      });
    } catch {
      toastManager.add({ type: "error", title: gt`Could not copy leaderboard` });
    }
  }

  return (
    <div className="flex min-h-0 flex-1 flex-col overflow-hidden">
      <div className="flex shrink-0 flex-wrap items-center justify-between gap-2 border-b border-border/70 px-3 py-1.5">
        <div className="flex flex-wrap items-center gap-2">
          <div className="w-56">
            <Select
              value={leagueId}
              onValueChange={(value) => {
                if (!value) return;
                setLeagueId(value);
                setRequestedGw(undefined);
                setInspectedMember(null);
              }}
            >
              <SelectTrigger size="compact">
                <SelectValue />
              </SelectTrigger>
              <SelectPopup>
                {profileState.leagues.length > 0 ? (
                  profileState.leagues.map((league) => (
                    <SelectItem key={league.id} value={league.slug || league.id}>
                      {`${league.name} (${formatCompactNumber(league.member_count)})`}
                    </SelectItem>
                  ))
                ) : (
                  <SelectItem value={DEFAULT_LEAGUE_ID}>
                    <T>Amenyah Discord League</T>
                  </SelectItem>
                )}
              </SelectPopup>
            </Select>
          </div>

          {hub ? (
            <div className="w-36">
              <Select
                value={String(hub.selectedGameweek)}
                onValueChange={(value) => {
                  if (!value) return;
                  const parsed = Number.parseInt(value, 10);
                  if (Number.isInteger(parsed)) {
                    setRequestedGw(parsed);
                    setInspectedMember(null);
                  }
                }}
              >
                <SelectTrigger size="compact">
                  <SelectValue />
                </SelectTrigger>
                <SelectPopup>
                  {hub.availableGameweeks.map((gw) => (
                    <SelectItem key={gw} value={String(gw)}>
                      {formatRoundLabel(gw, hub.roundLabels)}
                    </SelectItem>
                  ))}
                </SelectPopup>
              </Select>
            </div>
          ) : null}

          <div className="flex items-center gap-1">
            {SUB_TABS.map((tab) => (
              <Button
                key={tab.id}
                size="xs"
                variant={subTab === tab.id ? "secondary" : "ghost-muted"}
                onClick={() => setSubTab(tab.id)}
              >
                {messages(tab.label)}
              </Button>
            ))}
          </div>
        </div>

        <div className="flex items-center gap-1.5">
          {hub ? (
            <Badge variant="outline" size="sm">
              {gt`Code ${hub.league.code}`}
            </Badge>
          ) : null}
          <Button size="xs" variant="ghost-muted" onClick={props.onOpenFeedback}>
            <ExternalLinkIcon />
            <span>
              <T>Feedback</T>
            </span>
          </Button>
          <Button
            size="icon-xs"
            variant="ghost-muted"
            aria-label={gt`Refresh predictor`}
            onClick={() => setRefreshTick((tick) => tick + 1)}
            disabled={hubLoading}
          >
            <RefreshCwIcon />
          </Button>
        </div>
      </div>

      {hubLoading && !hub ? (
        <div className="flex flex-1 items-center justify-center p-10">
          <Spinner />
        </div>
      ) : hubError && !hub ? (
        <div className="p-6 text-xs text-destructive-foreground">{hubError}</div>
      ) : !hub ? null : (
        <div className="min-h-0 flex-1 overflow-y-auto overscroll-contain scrollbar-gutter-both p-3">
          <div className="mx-auto flex max-w-7xl flex-col gap-3">
            {/* Top KPI strip */}
            <div className="grid grid-cols-2 gap-2 sm:grid-cols-4">
              <div className="rounded-lg border border-border bg-card px-2.5 py-1.5">
                <div className="text-3xs uppercase tracking-wider text-muted-foreground">
                  <T>Members</T>
                </div>
                <div className="mt-0.5 text-base font-semibold text-foreground tabular-nums">
                  {formatCompactNumber(hub.standings.length)}
                </div>
              </div>
              <div className="rounded-lg border border-border bg-card px-2.5 py-1.5">
                <div className="text-3xs uppercase tracking-wider text-muted-foreground">
                  <T>Round fixtures</T>
                </div>
                <div className="mt-0.5 text-base font-semibold text-foreground tabular-nums">
                  {hub.fixtures.length}
                </div>
              </div>
              <div className="rounded-lg border border-border bg-card px-2.5 py-1.5">
                <div className="text-3xs uppercase tracking-wider text-muted-foreground">
                  <T>Scored</T>
                </div>
                <div className="mt-0.5 text-base font-semibold text-foreground tabular-nums">
                  {`${hub.fixtures.filter((f) => Boolean(f.scoring_completed_at)).length} / ${hub.fixtures.length}`}
                </div>
              </div>
              <div className="rounded-lg border border-border bg-card px-2.5 py-1.5">
                <div className="text-3xs uppercase tracking-wider text-muted-foreground">
                  <T>Health</T>
                </div>
                <div className="mt-0.5 flex items-center gap-1.5 text-sm font-semibold">
                  {criticalAnomalies.length > 0 ? (
                    <span className="flex items-center gap-1 text-destructive-foreground">
                      <AlertTriangleIcon className="size-4" />
                      {gt`${criticalAnomalies.length} stuck`}
                    </span>
                  ) : (
                    <span className="flex items-center gap-1 text-success-foreground">
                      <CheckCircle2Icon className="size-4" />
                      <T>Healthy</T>
                    </span>
                  )}
                </div>
              </div>
            </div>

            {subTab === "fixtures" ? (
              <div className="space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex flex-wrap items-center gap-1.5">
                    <Button
                      size="xs"
                      variant="outline"
                      disabled={checkingAiResults || unfinishedFixtures.length === 0}
                      onClick={() => void handleAiCheckScores()}
                    >
                      {checkingAiResults ? <Spinner /> : <SearchIcon />}
                      <span>
                        {checkingAiResults ? <T>Checking live scores…</T> : <T>AI check scores</T>}
                      </span>
                    </Button>
                    <Button size="xs" variant="ghost-muted" onClick={() => setSubTab("custom")}>
                      <CalendarPlusIcon />
                      <span>
                        <T>Add custom match</T>
                      </span>
                    </Button>
                  </div>
                  {aiResultsSummary ? (
                    <span className="text-2xs text-muted-foreground">{aiResultsSummary}</span>
                  ) : null}
                </div>

                {aiResultsError ? (
                  <p className="text-xs text-destructive-foreground">{aiResultsError}</p>
                ) : null}

                {anomalies.length > 0 ? (
                  <div className="space-y-2 rounded-lg border border-warning/40 bg-warning/10 p-3">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="flex items-center gap-1.5 text-xs font-semibold text-foreground">
                        <AlertTriangleIcon className="size-4 text-warning" />
                        <span>
                          {gt`${anomalies.length} fixture health alert(s) in ${formatRoundLabel(hub.selectedGameweek, hub.roundLabels)}`}
                        </span>
                      </div>
                      <Button
                        size="xs"
                        variant="default"
                        disabled={launchingThread}
                        onClick={() =>
                          void launchPredictorThread(
                            buildFixtureDebugPrompt(
                              hub.league.slug || hub.league.id,
                              hub.league.name,
                              hub.selectedGameweek,
                              anomalies.map((item) => item.fixture),
                              anomalies,
                            ),
                            gt`Predictor debug draft ready`,
                          )
                        }
                      >
                        {launchingThread ? <Spinner /> : <MessageSquarePlusIcon />}
                        <span>
                          <T>Debug stuck fixtures in thread</T>
                        </span>
                      </Button>
                    </div>
                    <div className="space-y-1 text-2xs text-muted-foreground">
                      {anomalies.slice(0, 6).map((item) => (
                        <div key={`${item.kind}:${item.fixture.fixture_id}`}>
                          <span className="font-medium text-foreground">
                            {`${item.fixture.home_team} vs ${item.fixture.away_team}`}
                          </span>
                          {item.kind === "unscored_ft"
                            ? gt` (#${item.fixture.fixture_id}): Finished (${item.statusCode}) but points are not saved yet`
                            : item.kind === "stuck_locked"
                              ? gt` (#${item.fixture.fixture_id}): Kickoff passed ${item.hoursElapsed}h ago, still ${item.statusCode}`
                              : gt` (#${item.fixture.fixture_id}): No 1X2 odds cached yet`}
                        </div>
                      ))}
                    </div>
                  </div>
                ) : null}

                <div className="divide-y divide-border/70 rounded-lg border border-border bg-card">
                  {hub.fixtures.length === 0 ? (
                    <div className="p-8 text-center text-xs text-muted-foreground">
                      <T>
                        No fixtures published for this round yet. Open Slate Builder to add matches.
                      </T>
                    </div>
                  ) : (
                    hub.fixtures.map((fixture) => {
                      const statusInfo = classifyFixtureStatus(fixture, nowMs);
                      const statusLabel =
                        statusInfo.kind === "scored"
                          ? gt`${statusInfo.code} · Scored`
                          : statusInfo.kind === "pending_pts"
                            ? gt`${statusInfo.code} · Pending pts`
                            : statusInfo.kind === "live_elapsed"
                              ? gt`LIVE ${statusInfo.code}'`
                              : statusInfo.kind === "live"
                                ? gt`LIVE ${statusInfo.code}`
                                : statusInfo.kind === "stuck_locked"
                                  ? gt`Locked (${statusInfo.code})`
                                  : statusInfo.kind === "locked"
                                    ? gt`Locked`
                                    : statusInfo.code;
                      const hasScore =
                        fixture.actual_home_score !== null && fixture.actual_away_score !== null;
                      const isCustom = isCustomPredictorFixture(fixture.fixture_id);
                      const aiSuggestion = aiSuggestions[fixture.fixture_id];
                      const isEditing = editingFixtureId === fixture.fixture_id;
                      return (
                        <div key={fixture.fixture_id} className="px-3.5 py-2.5">
                          <div className="flex flex-wrap items-center justify-between gap-2.5">
                            <div className="min-w-0 flex-1 space-y-1">
                              <div className="flex flex-wrap items-center gap-1.5">
                                <Badge variant={statusInfo.variant} size="sm">
                                  {statusLabel}
                                </Badge>
                                {isCustom ? (
                                  <Badge variant="info" size="sm">
                                    <T>Custom</T>
                                  </Badge>
                                ) : null}
                                {aiSuggestion &&
                                aiSuggestion.homeScore !== null &&
                                aiSuggestion.awayScore !== null ? (
                                  <Badge variant="secondary" size="sm">
                                    {gt`AI: ${aiSuggestion.homeScore}-${aiSuggestion.awayScore} (${aiSuggestion.status})`}
                                  </Badge>
                                ) : null}
                                <span className="text-2xs text-muted-foreground">
                                  {fixture.competition_name}
                                </span>
                                <span className="font-mono text-2xs text-muted-foreground">
                                  #{fixture.fixture_id}
                                </span>
                                <span className="text-2xs text-muted-foreground tabular-nums">
                                  {formatShortDateTime(fixture.kickoff_time)}
                                </span>
                              </div>

                              <div className="flex flex-wrap items-center gap-2 text-xs font-medium text-foreground">
                                {fixture.home_badge_url ? (
                                  <img
                                    src={fixture.home_badge_url}
                                    alt=""
                                    loading="lazy"
                                    className="size-4 object-contain"
                                  />
                                ) : null}
                                <span>{fixture.home_team}</span>
                                <span className="rounded bg-muted px-1.5 py-0.5 font-mono text-xs tabular-nums">
                                  {hasScore
                                    ? `${fixture.actual_home_score} - ${fixture.actual_away_score}`
                                    : "vs"}
                                </span>
                                <span>{fixture.away_team}</span>
                                {fixture.away_badge_url ? (
                                  <img
                                    src={fixture.away_badge_url}
                                    alt=""
                                    loading="lazy"
                                    className="size-4 object-contain"
                                  />
                                ) : null}
                              </div>

                              {fixture.difficulty_points ? (
                                <div className="flex flex-wrap items-center gap-2 text-2xs text-muted-foreground tabular-nums">
                                  <span>
                                    {gt`Pts: H ${fixture.difficulty_points.home} · D ${fixture.difficulty_points.draw} · A ${fixture.difficulty_points.away}`}
                                  </span>
                                  {fixture.odds_bookmaker_name ? (
                                    <span>{fixture.odds_bookmaker_name}</span>
                                  ) : null}
                                </div>
                              ) : null}
                            </div>

                            <div className="flex shrink-0 items-center gap-1">
                              {fixture.locked === 1 ? (
                                <LockIcon className="size-3.5 text-muted-foreground" />
                              ) : null}
                              <Button
                                size="xs"
                                variant={isEditing ? "secondary" : "outline"}
                                onClick={() =>
                                  setEditingFixtureId(isEditing ? null : fixture.fixture_id)
                                }
                              >
                                <SlidersHorizontalIcon />
                                <span>
                                  <T>Grade / Edit</T>
                                </span>
                              </Button>
                              <Button
                                size="xs"
                                variant="ghost-muted"
                                disabled={launchingThread}
                                onClick={() =>
                                  void launchPredictorThread(
                                    buildFixtureDebugPrompt(
                                      hub.league.slug || hub.league.id,
                                      hub.league.name,
                                      hub.selectedGameweek,
                                      [fixture],
                                    ),
                                    gt`Fixture debug draft ready`,
                                  )
                                }
                              >
                                <MessageSquarePlusIcon />
                                <span>
                                  <T>Fix in thread</T>
                                </span>
                              </Button>
                            </div>
                          </div>

                          {isEditing ? (
                            <PredictorFixtureInlineControls
                              fixture={fixture}
                              aiSuggestion={aiSuggestion}
                              onClose={() => setEditingFixtureId(null)}
                              onMutated={() => setRefreshTick((tick) => tick + 1)}
                            />
                          ) : null}
                        </div>
                      );
                    })
                  )}
                </div>
              </div>
            ) : subTab === "standings" ? (
              <div className="space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex flex-wrap items-center gap-1">
                    <Button
                      size="xs"
                      variant={standingsScope === "overall" ? "secondary" : "ghost-muted"}
                      onClick={() => setStandingsScope("overall")}
                    >
                      <TrophyIcon />
                      <span>
                        <T>Season overall</T>
                      </span>
                    </Button>
                    <Button
                      size="xs"
                      variant={standingsScope === "gameweek" ? "secondary" : "ghost-muted"}
                      onClick={() => setStandingsScope("gameweek")}
                    >
                      {formatRoundLabel(hub.selectedGameweek, hub.roundLabels)}
                    </Button>
                    <Button
                      size="xs"
                      variant={standingsScope === "monthly" ? "secondary" : "ghost-muted"}
                      onClick={() => setStandingsScope("monthly")}
                    >
                      <T>Monthly</T>
                    </Button>
                    {standingsScope === "monthly" && hub.availableMonths.length > 0 ? (
                      <div className="ml-1 w-36">
                        <Select
                          value={activeMonth}
                          onValueChange={(value) => {
                            if (value) setSelectedMonth(value);
                          }}
                        >
                          <SelectTrigger size="compact">
                            <SelectValue />
                          </SelectTrigger>
                          <SelectPopup>
                            {hub.availableMonths.map((month) => (
                              <SelectItem key={month.key} value={month.key}>
                                {month.label}
                              </SelectItem>
                            ))}
                          </SelectPopup>
                        </Select>
                      </div>
                    ) : null}
                  </div>

                  <div className="flex items-center gap-1.5">
                    <div className="w-52">
                      <Input
                        size="compact"
                        placeholder={gt`Filter username or Discord…`}
                        value={memberSearch}
                        onChange={(event) => setMemberSearch(event.target.value)}
                      />
                    </div>
                    <Button
                      size="xs"
                      variant="outline"
                      onClick={() => void handleCopyDiscordBoard()}
                    >
                      <CopyIcon />
                      <span>
                        <T>Copy Discord Top 15</T>
                      </span>
                    </Button>
                  </div>
                </div>

                {inspectedMember ? (
                  <PredictorMemberInspector
                    leagueId={hub.league.slug || hub.league.id}
                    season={hub.season}
                    gameweek={hub.selectedGameweek}
                    roundLabel={formatRoundLabel(hub.selectedGameweek, hub.roundLabels)}
                    member={inspectedMember}
                    canRemove={hub.isCommissioner || hub.isLeagueOwner}
                    onClose={() => setInspectedMember(null)}
                    onOpenPlayer={props.onOpenPlayer}
                    onMutated={() => setRefreshTick((tick) => tick + 1)}
                  />
                ) : null}

                <div className="divide-y divide-border/70 rounded-lg border border-border bg-card">
                  {standingsScope === "monthly" && monthlyKey && monthlyState.key !== monthlyKey ? (
                    <div className="flex justify-center p-8">
                      <Spinner />
                    </div>
                  ) : standingsScope === "overall" ? (
                    filteredOverall.slice(0, 100).map((row, idx) => (
                      <button
                        key={row.user_id}
                        type="button"
                        onClick={() =>
                          setInspectedMember({
                            id: row.user_id,
                            username: row.username,
                            discord: row.discord_username,
                          })
                        }
                        className="flex w-full items-center justify-between gap-2 px-3.5 py-2 text-left transition-colors hover:bg-accent/45"
                      >
                        <div className="flex min-w-0 items-center gap-2.5">
                          <span className="w-7 font-mono text-2xs text-muted-foreground tabular-nums">
                            #{idx + 1}
                          </span>
                          <div className="min-w-0">
                            <div className="truncate text-xs font-medium text-foreground">
                              {row.username}
                              {row.discord_username ? (
                                <span className="ml-1.5 text-2xs font-normal text-muted-foreground">
                                  @{row.discord_username}
                                </span>
                              ) : null}
                            </div>
                            <div className="text-2xs text-muted-foreground tabular-nums">
                              {gt`${row.correct_scores} exact · ${row.correct_results} results · ${row.gameweeks_played} wks`}
                            </div>
                          </div>
                        </div>
                        <Badge variant="secondary" size="sm">
                          {gt`${row.total_points} pts`}
                        </Badge>
                      </button>
                    ))
                  ) : standingsScope === "gameweek" ? (
                    filteredGw.slice(0, 100).map((row, idx) => (
                      <button
                        key={row.user_id}
                        type="button"
                        onClick={() =>
                          setInspectedMember({
                            id: row.user_id,
                            username: row.username,
                            discord: row.discord_username,
                          })
                        }
                        className="flex w-full items-center justify-between gap-2 px-3.5 py-2 text-left transition-colors hover:bg-accent/45"
                      >
                        <div className="flex min-w-0 items-center gap-2.5">
                          <span className="w-7 font-mono text-2xs text-muted-foreground tabular-nums">
                            #{idx + 1}
                          </span>
                          <div className="min-w-0">
                            <div className="truncate text-xs font-medium text-foreground">
                              {row.username}
                              {row.discord_username ? (
                                <span className="ml-1.5 text-2xs font-normal text-muted-foreground">
                                  @{row.discord_username}
                                </span>
                              ) : null}
                            </div>
                            <div className="text-2xs text-muted-foreground tabular-nums">
                              {gt`${row.correct_scores} exact`}
                            </div>
                          </div>
                        </div>
                        <Badge variant="secondary" size="sm">
                          {gt`${row.points} pts`}
                        </Badge>
                      </button>
                    ))
                  ) : (
                    filteredMonthly.slice(0, 100).map((row, idx) => (
                      <button
                        key={row.user_id}
                        type="button"
                        onClick={() =>
                          setInspectedMember({
                            id: row.user_id,
                            username: row.username,
                            discord: row.discord_username,
                          })
                        }
                        className="flex w-full items-center justify-between gap-2 px-3.5 py-2 text-left transition-colors hover:bg-accent/45"
                      >
                        <div className="flex min-w-0 items-center gap-2.5">
                          <span className="w-7 font-mono text-2xs text-muted-foreground tabular-nums">
                            #{idx + 1}
                          </span>
                          <span className="truncate text-xs font-medium text-foreground">
                            {row.username}
                          </span>
                        </div>
                        <Badge variant="secondary" size="sm">
                          {gt`${row.total_points ?? row.points ?? 0} pts`}
                        </Badge>
                      </button>
                    ))
                  )}
                </div>
              </div>
            ) : subTab === "slate" ? (
              <PredictorSlateBuilder
                leagueId={hub.league.slug || hub.league.id}
                defaultGameweek={hub.nextWeeklyGameweek || hub.selectedGameweek}
                availableGameweeks={hub.availableGameweeks}
                roundLabels={hub.roundLabels}
                onPublished={() => {
                  setRefreshTick((tick) => tick + 1);
                  setSubTab("fixtures");
                }}
              />
            ) : (
              <PredictorCustomAiPanel
                leagueId={hub.league.slug || hub.league.id}
                season={hub.season}
                defaultGameweek={hub.nextWeeklyGameweek || hub.selectedGameweek}
                availableGameweeks={hub.availableGameweeks}
                roundLabels={hub.roundLabels}
                fetchedAt={hubState.fetchedAt}
                onFixtureSaved={() => setRefreshTick((tick) => tick + 1)}
              />
            )}
          </div>
        </div>
      )}
    </div>
  );
}

interface MemberScoresFetchState {
  readonly key: string;
  readonly data: PredictMemberWeekScoresResponse | null;
  readonly error: string | null;
}

function PredictorMemberInspector(props: {
  readonly leagueId: string;
  readonly season: number;
  readonly gameweek: number;
  readonly roundLabel: string;
  readonly member: {
    readonly id: string;
    readonly username: string;
    readonly discord: string | null;
  };
  readonly canRemove: boolean;
  readonly onClose: () => void;
  readonly onOpenPlayer: (accountId: string) => void;
  readonly onMutated: () => void;
}) {
  const gt = useGT();
  const [refreshTick, setRefreshTick] = useState(1);
  const [fetchState, setFetchState] = useState<MemberScoresFetchState>({
    key: "",
    data: null,
    error: null,
  });
  const [editingFixture, setEditingFixture] = useState<PredictFixtureItem | null>(null);
  const [homeScore, setHomeScore] = useState("0");
  const [awayScore, setAwayScore] = useState("0");
  const [reason, setReason] = useState("");
  const [preview, setPreview] = useState<PredictorPreviewPayload | null>(null);
  const [busy, setBusy] = useState(false);
  const [actionError, setActionError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);
  const [confirmRemove, setConfirmRemove] = useState(false);

  const requestKey = `${props.leagueId}\0${props.gameweek}\0${props.member.id}\0${refreshTick}`;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- loads selected member's exact picks and scores for this round
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .getPredictMemberWeekScores(
        props.leagueId,
        props.gameweek,
        props.member.id,
        controller.signal,
      )
      .then((data) => setFetchState({ key: requestKey, data, error: null }))
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setFetchState({
          key: requestKey,
          data: null,
          error: cause instanceof Error ? cause.message : gt`Could not load member picks.`,
        });
      });
    return () => controller.abort();
  }, [props.leagueId, props.gameweek, props.member.id, requestKey, gt]);

  const loading = fetchState.key !== requestKey;
  const fixtures = fetchState.data?.fixtures ?? [];

  async function handlePreview(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!editingFixture) return;
    const h = Number.parseInt(homeScore, 10);
    const a = Number.parseInt(awayScore, 10);
    if (!Number.isSafeInteger(h) || h < 0 || !Number.isSafeInteger(a) || a < 0) {
      setActionError(gt`Enter non-negative integer scores.`);
      return;
    }
    setBusy(true);
    setActionError(null);
    setNotice(null);
    try {
      const response = await teamsAdminClient.previewPrediction(props.member.id, {
        operation: "preview",
        season: props.season,
        round: props.gameweek,
        fixtureId: editingFixture.fixture_id,
        homeScore: h,
        awayScore: a,
      });
      setPreview(response.preview);
    } catch (cause) {
      setActionError(cause instanceof Error ? cause.message : gt`Could not preview correction.`);
    }
    setBusy(false);
  }

  async function handleSaveCorrection() {
    if (!preview) return;
    setBusy(true);
    setActionError(null);
    try {
      await teamsAdminClient.savePrediction(props.member.id, {
        operation: "save",
        season: preview.season,
        round: preview.round,
        fixtureId: preview.fixtureId,
        homeScore: preview.after.home,
        awayScore: preview.after.away,
        confirm: true,
        expectedToken: preview.token,
        commandId: newCommandId(),
        reason: reason.trim() || "Predictor correction",
      });
      setPreview(null);
      setEditingFixture(null);
      setNotice(gt`Score correction saved for @${props.member.username}.`);
      setRefreshTick((tick) => tick + 1);
      props.onMutated();
    } catch (cause) {
      setActionError(cause instanceof Error ? cause.message : gt`Could not save correction.`);
    }
    setBusy(false);
  }

  async function handleRemoveMember() {
    setBusy(true);
    setActionError(null);
    try {
      await teamsAdminClient.removePredictMember(props.leagueId, props.member.id);
      toastManager.add({
        type: "success",
        title: gt`Removed @${props.member.username} from league`,
      });
      props.onMutated();
      props.onClose();
    } catch (cause) {
      setActionError(cause instanceof Error ? cause.message : gt`Could not remove member.`);
    }
    setBusy(false);
  }

  return (
    <div className="space-y-3 rounded-lg border border-border bg-card p-3.5">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div>
          <div className="flex flex-wrap items-center gap-1.5 text-sm font-semibold text-foreground">
            <span>{props.member.username}</span>
            {props.member.discord ? (
              <Badge variant="outline" size="sm">
                @{props.member.discord}
              </Badge>
            ) : null}
            <Badge variant="secondary" size="sm">
              {props.roundLabel}
            </Badge>
          </div>
          <div className="font-mono text-2xs text-muted-foreground">{props.member.id}</div>
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <Button size="xs" variant="outline" onClick={() => props.onOpenPlayer(props.member.id)}>
            <UserIcon />
            <span>
              <T>Full profile</T>
            </span>
          </Button>
          {props.canRemove ? (
            confirmRemove ? (
              <Button
                size="xs"
                variant="destructive"
                disabled={busy}
                onClick={() => void handleRemoveMember()}
              >
                <Trash2Icon />
                <span>
                  <T>Confirm kick</T>
                </span>
              </Button>
            ) : (
              <Button size="xs" variant="ghost-muted" onClick={() => setConfirmRemove(true)}>
                <Trash2Icon />
                <span>
                  <T>Kick</T>
                </span>
              </Button>
            )
          ) : null}
          <Button
            size="icon-xs"
            variant="ghost-muted"
            aria-label={gt`Close member inspector`}
            onClick={props.onClose}
          >
            <XIcon />
          </Button>
        </div>
      </div>

      {fetchState.error ? (
        <p className="text-xs text-destructive-foreground">{fetchState.error}</p>
      ) : null}
      {actionError ? <p className="text-xs text-destructive-foreground">{actionError}</p> : null}
      {notice ? <p className="text-xs text-success-foreground">{notice}</p> : null}

      {editingFixture ? (
        <form
          onSubmit={(event) => void handlePreview(event)}
          className="space-y-2 rounded-md border border-border/70 bg-muted/35 p-2.5"
        >
          <div className="flex items-center justify-between text-xs font-medium text-foreground">
            <span>
              {gt`Correct pick: ${editingFixture.home_team} vs ${editingFixture.away_team}`}
            </span>
            <Button
              size="xs"
              variant="ghost-muted"
              onClick={() => {
                setEditingFixture(null);
                setPreview(null);
              }}
            >
              <T>Cancel</T>
            </Button>
          </div>
          <div className="grid grid-cols-[72px_72px_1fr_auto] gap-2">
            <Input
              size="compact"
              type="number"
              font="mono"
              value={homeScore}
              onChange={(event) => setHomeScore(event.target.value)}
            />
            <Input
              size="compact"
              type="number"
              font="mono"
              value={awayScore}
              onChange={(event) => setAwayScore(event.target.value)}
            />
            <Input
              size="compact"
              placeholder={gt`Audit reason (optional)`}
              value={reason}
              onChange={(event) => setReason(event.target.value)}
            />
            <Button type="submit" size="compact" variant="outline" disabled={busy}>
              {busy ? <Spinner /> : <T>Preview</T>}
            </Button>
          </div>

          {preview ? (
            <div className="flex flex-wrap items-center justify-between gap-2 rounded-md border border-border bg-card px-2.5 py-2 text-xs">
              <div className="tabular-nums">
                {gt`${preview.before.home}-${preview.before.away} (${preview.before.points ?? 0} pts) -> ${preview.after.home}-${preview.after.away} (${preview.after.points ?? 0} pts) · Total ${preview.before.totalPoints} -> ${preview.after.totalPoints}`}
              </div>
              <Button
                size="xs"
                variant="default"
                disabled={busy}
                onClick={() => void handleSaveCorrection()}
              >
                {busy ? <Spinner /> : <SendIcon />}
                <span>
                  <T>Confirm & save</T>
                </span>
              </Button>
            </div>
          ) : null}
        </form>
      ) : null}

      {loading && fixtures.length === 0 ? (
        <div className="flex justify-center p-6">
          <Spinner />
        </div>
      ) : (
        <div className="divide-y divide-border/60 rounded-md border border-border/70">
          {fixtures.map((fixture) => {
            const hasPick =
              fixture.predicted_home_score !== null &&
              fixture.predicted_home_score !== undefined &&
              fixture.predicted_away_score !== null &&
              fixture.predicted_away_score !== undefined;
            return (
              <div
                key={fixture.fixture_id}
                className="flex flex-wrap items-center justify-between gap-2 px-3 py-2 text-xs"
              >
                <div className="min-w-0 flex-1">
                  <span className="font-medium text-foreground">
                    {`${fixture.home_team} vs ${fixture.away_team}`}
                  </span>
                  <div className="flex flex-wrap items-center gap-2 text-2xs text-muted-foreground tabular-nums">
                    <span>
                      {hasPick
                        ? gt`Pick ${fixture.predicted_home_score}-${fixture.predicted_away_score}`
                        : gt`No pick`}
                    </span>
                    {fixture.actual_home_score !== null && fixture.actual_away_score !== null ? (
                      <span>{gt`FT ${fixture.actual_home_score}-${fixture.actual_away_score}`}</span>
                    ) : null}
                    {fixture.points !== null && fixture.points !== undefined ? (
                      <Badge variant="secondary" size="sm">
                        {gt`${fixture.points} pts`}
                      </Badge>
                    ) : null}
                  </div>
                </div>
                <Button
                  size="xs"
                  variant="outline"
                  disabled={!hasPick}
                  onClick={() => {
                    setEditingFixture(fixture);
                    setHomeScore(String(fixture.predicted_home_score ?? 0));
                    setAwayScore(String(fixture.predicted_away_score ?? 0));
                    setPreview(null);
                    setActionError(null);
                  }}
                >
                  <T>Correct</T>
                </Button>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

interface SlateFetchState {
  readonly key: string;
  readonly data: PredictSlatePickerResponse | null;
  readonly error: string | null;
}

function PredictorSlateBuilder(props: {
  readonly leagueId: string;
  readonly defaultGameweek: number;
  readonly availableGameweeks: ReadonlyArray<number>;
  readonly roundLabels: Readonly<Record<string, string>>;
  readonly onPublished: () => void;
}) {
  const gt = useGT();
  const [gameweek, setGameweek] = useState(props.defaultGameweek);
  const [title, setTitle] = useState("");
  const [search, setSearch] = useState("");
  const [compFilter, setCompFilter] = useState("all");
  const [selectedIds, setSelectedIds] = useState<ReadonlyArray<number>>([]);
  const [seededKey, setSeededKey] = useState("");
  const [publishing, setPublishing] = useState(false);
  const [publishError, setPublishError] = useState<string | null>(null);
  const [fetchState, setFetchState] = useState<SlateFetchState>({
    key: "",
    data: null,
    error: null,
  });

  const requestKey = `${props.leagueId}\0${gameweek}`;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- fetches upcoming API-Football matches for the chosen round
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .getPredictSlateFixtures(props.leagueId, gameweek, controller.signal)
      .then((data) => setFetchState({ key: requestKey, data, error: null }))
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setFetchState({
          key: requestKey,
          data: null,
          error: cause instanceof Error ? cause.message : gt`Could not load upcoming fixtures.`,
        });
      });
    return () => controller.abort();
  }, [props.leagueId, gameweek, requestKey, gt]);

  if (fetchState.key === requestKey && fetchState.data && seededKey !== requestKey) {
    setSeededKey(requestKey);
    setSelectedIds(fetchState.data.selectedFixtureIds);
  }

  const loading = fetchState.key !== requestKey;
  const data = fetchState.key === requestKey ? fetchState.data : null;
  const fixtures = data?.fixtures ?? [];
  const maxPick = data?.maxPickCount ?? 22;

  const competitions = [
    ...new Set(fixtures.map((f) => f.competitionName).filter((name) => name.length > 0)),
  ].toSorted();

  const searchLower = search.trim().toLowerCase();
  const visibleFixtures = fixtures.filter((fixture) => {
    if (compFilter !== "all" && fixture.competitionName !== compFilter) return false;
    if (!searchLower) return true;
    return (
      fixture.homeTeam.toLowerCase().includes(searchLower) ||
      fixture.awayTeam.toLowerCase().includes(searchLower) ||
      fixture.competitionName.toLowerCase().includes(searchLower) ||
      fixture.competitionCountry.toLowerCase().includes(searchLower)
    );
  });

  const fixtureById = new Map<number, PredictSlatePickerFixture>();
  for (const fixture of fixtures) {
    fixtureById.set(fixture.fixtureId, fixture);
  }

  function toggleFixture(id: number) {
    setSelectedIds((current) => {
      if (current.includes(id)) return current.filter((item) => item !== id);
      if (current.length >= maxPick) return current;
      return [...current, id];
    });
  }

  function moveSelected(index: number, delta: -1 | 1) {
    setSelectedIds((current) => {
      const target = index + delta;
      if (target < 0 || target >= current.length) return current;
      const copy = [...current];
      const temp = copy[index]!;
      copy[index] = copy[target]!;
      copy[target] = temp;
      return copy;
    });
  }

  async function handlePublish() {
    if (selectedIds.length === 0) {
      setPublishError(gt`Select at least 1 fixture before publishing.`);
      return;
    }
    setPublishing(true);
    setPublishError(null);
    try {
      await teamsAdminClient.publishPredictSlate({
        leagueId: props.leagueId,
        gameweek,
        ...(title.trim() ? { title: title.trim() } : {}),
        fixtureIds: selectedIds,
      });
      toastManager.add({
        type: "success",
        title: gt`Slate published`,
        description: gt`Published ${selectedIds.length} match(es) to ${formatRoundLabel(gameweek, props.roundLabels)}.`,
      });
      props.onPublished();
    } catch (cause) {
      setPublishError(cause instanceof Error ? cause.message : gt`Could not publish slate.`);
    }
    setPublishing(false);
  }

  return (
    <div className="space-y-3">
      <div className="space-y-2.5 rounded-lg border border-border bg-card p-3.5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-2">
            <div className="w-36">
              <Select
                value={String(gameweek)}
                onValueChange={(value) => {
                  if (!value) return;
                  const parsed = Number.parseInt(value, 10);
                  if (Number.isInteger(parsed)) setGameweek(parsed);
                }}
              >
                <SelectTrigger size="compact">
                  <SelectValue />
                </SelectTrigger>
                <SelectPopup>
                  {props.availableGameweeks.map((gw) => (
                    <SelectItem key={gw} value={String(gw)}>
                      {formatRoundLabel(gw, props.roundLabels)}
                    </SelectItem>
                  ))}
                </SelectPopup>
              </Select>
            </div>
            <div className="w-48">
              <Input
                size="compact"
                placeholder={gt`Optional round title`}
                value={title}
                onChange={(event) => setTitle(event.target.value)}
              />
            </div>
            {data?.window ? (
              <span className="font-mono text-2xs text-muted-foreground">
                {`${data.window.start} -> ${data.window.end}`}
              </span>
            ) : null}
          </div>

          <div className="flex items-center gap-2">
            <Badge variant="secondary" size="sm">
              {gt`${selectedIds.length} / ${maxPick} selected`}
            </Badge>
            <Button
              size="xs"
              variant="default"
              disabled={publishing || selectedIds.length === 0}
              onClick={() => void handlePublish()}
            >
              {publishing ? <Spinner /> : <CalendarPlusIcon />}
              <span>
                <T>Publish slate</T>
              </span>
            </Button>
          </div>
        </div>

        {fetchState.error ? (
          <p className="text-xs text-destructive-foreground">{fetchState.error}</p>
        ) : null}
        {publishError ? (
          <p className="text-xs text-destructive-foreground">{publishError}</p>
        ) : null}
        {data?.dataNotice ? (
          <p className="text-2xs text-muted-foreground">{data.dataNotice}</p>
        ) : null}

        <div className="flex flex-wrap items-center gap-1.5">
          <div className="min-w-44 flex-1">
            <Input
              size="compact"
              placeholder={gt`Search team, country, or competition…`}
              value={search}
              onChange={(event) => setSearch(event.target.value)}
            />
          </div>
          <Button
            size="xs"
            variant={compFilter === "all" ? "secondary" : "ghost-muted"}
            onClick={() => setCompFilter("all")}
          >
            <T>All competitions</T>
          </Button>
          {competitions.slice(0, 8).map((comp) => (
            <Button
              key={comp}
              size="xs"
              variant={compFilter === comp ? "secondary" : "ghost-muted"}
              onClick={() => setCompFilter(compFilter === comp ? "all" : comp)}
            >
              {comp}
            </Button>
          ))}
        </div>
      </div>

      {selectedIds.length > 0 ? (
        <div className="space-y-1.5 rounded-lg border border-border bg-card p-3">
          <div className="text-xs font-medium text-foreground">
            <T>Selected match order</T>
          </div>
          <div className="divide-y divide-border/60">
            {selectedIds.map((id, index) => {
              const fixture = fixtureById.get(id);
              return (
                <div key={id} className="flex items-center justify-between gap-2 py-1.5 text-xs">
                  <div className="min-w-0 flex-1 truncate">
                    <span className="mr-2 font-mono text-2xs text-muted-foreground">
                      {index + 1}.
                    </span>
                    <span className="font-medium text-foreground">
                      {fixture ? `${fixture.homeTeam} vs ${fixture.awayTeam}` : `#${id}`}
                    </span>
                    {fixture ? (
                      <span className="ml-2 text-2xs text-muted-foreground">
                        {fixture.competitionName}
                      </span>
                    ) : null}
                  </div>
                  <div className="flex shrink-0 items-center gap-1">
                    <Button
                      size="icon-xs"
                      variant="ghost-muted"
                      aria-label={gt`Move up`}
                      disabled={index === 0}
                      onClick={() => moveSelected(index, -1)}
                    >
                      <ArrowUpIcon />
                    </Button>
                    <Button
                      size="icon-xs"
                      variant="ghost-muted"
                      aria-label={gt`Move down`}
                      disabled={index === selectedIds.length - 1}
                      onClick={() => moveSelected(index, 1)}
                    >
                      <ArrowDownIcon />
                    </Button>
                    <Button
                      size="icon-xs"
                      variant="ghost-muted"
                      aria-label={gt`Remove match`}
                      onClick={() => toggleFixture(id)}
                    >
                      <XIcon />
                    </Button>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      ) : null}

      <div className="divide-y divide-border/70 rounded-lg border border-border bg-card">
        {loading ? (
          <div className="flex justify-center p-8">
            <Spinner />
          </div>
        ) : visibleFixtures.length === 0 ? (
          <div className="p-8 text-center text-xs text-muted-foreground">
            <T>No upcoming fixtures matched your search for this window.</T>
          </div>
        ) : (
          visibleFixtures.map((fixture) => {
            const picked = selectedIds.includes(fixture.fixtureId);
            return (
              <div
                key={fixture.fixtureId}
                className="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2"
              >
                <div className="min-w-0 flex-1">
                  <div className="flex flex-wrap items-center gap-1.5 text-xs font-medium text-foreground">
                    <span>{`${fixture.homeTeam} vs ${fixture.awayTeam}`}</span>
                    <Badge variant="outline" size="sm">
                      {fixture.competitionName}
                    </Badge>
                  </div>
                  <div className="text-2xs text-muted-foreground tabular-nums">
                    {`${formatShortDateTime(fixture.kickoffTime)} · ${fixture.competitionCountry} · #${fixture.fixtureId}`}
                  </div>
                </div>
                <Button
                  size="xs"
                  variant={picked ? "secondary" : "outline"}
                  disabled={!picked && selectedIds.length >= maxPick}
                  onClick={() => toggleFixture(fixture.fixtureId)}
                >
                  {picked ? <T>Selected</T> : <T>Add</T>}
                </Button>
              </div>
            );
          })
        )}
      </div>
    </div>
  );
}
