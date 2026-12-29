import { scopeProjectRef } from "@t3tools/client-runtime/environment";
import { useNavigate } from "@tanstack/react-router";
import { msg, T, useGT, useMessages } from "gt-react";
import {
  ArrowLeftIcon,
  AwardIcon,
  BanIcon,
  CoinsIcon,
  CopyIcon,
  CrownIcon,
  GiftIcon,
  HistoryIcon,
  MessageSquarePlusIcon,
  MessageSquareWarningIcon,
  RefreshCwIcon,
  SearchIcon,
  ShieldAlertIcon,
  TargetIcon,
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
import { Switch } from "~/components/ui/switch";
import { toastManager } from "~/components/ui/toast";

import {
  type AchievementGroupSummary,
  type AchievementTeamProgress,
  achievementTeamKey,
  type AdminAccountDetail,
  type AdminAccountSummary,
  type AdminCardCatalogueItem,
  type FeedbackReport,
  formatCompactNumber,
  formatRelativeTime,
  formatShortDateTime,
  newCommandId,
  type PredictorFixtureItem,
  type PredictorPreviewPayload,
  type PredictorStateResponse,
  teamsAdminClient,
} from "./teamsAdminClient";
import {
  DEFAULT_256TEAMS_REPO,
  find256TeamsProject,
  resolveLaunchModelSelection,
  useTeamsAdminLaunchProvider,
} from "./teamsAdminLaunch";

const CARD_ARTWORK_ORIGIN = "https://www.256teams.com";

interface TeamsAdminPlayersViewProps {
  readonly compact: boolean;
  readonly initialAccountId?: string | null | undefined;
  readonly onOpenAudit: (targetId: string) => void;
  readonly onOpenFeedback?: (reportId: string) => void;
  readonly onMutated: () => void;
}

type PlayerSubTab =
  | "balances"
  | "membership"
  | "moderation"
  | "cards"
  | "achievements"
  | "predictor"
  | "feedback";

type PlayerSegmentFilter = "all" | "banned" | "rename" | "supporter" | "no_club";

const PLAYER_SEGMENT_FILTERS = [
  { value: "all" as const, label: msg("All") },
  { value: "supporter" as const, label: msg("Supporter") },
  { value: "banned" as const, label: msg("Banned") },
  { value: "rename" as const, label: msg("Rename") },
  { value: "no_club" as const, label: msg("No club") },
] as const;

function buildPlayerDebugSnapshot(account: AdminAccountDetail): string {
  const lines = [
    `256teams player debug snapshot for @${account.username}:`,
    `- Account ID: ${account.id}`,
    ...(account.email ? [`- Email: ${account.email}`] : []),
    `- Joined: ${formatShortDateTime(account.createdAt)}`,
    `- Wallet: ${account.coins.toLocaleString()} coins, ${account.gems.toLocaleString()} gems`,
    account.club
      ? `- Club: ${account.club.name ?? "Unnamed"} (Lv.${account.club.level ?? 1}, money ${account.club.money.toLocaleString()}, v${account.club.version})`
      : "- Club: None",
    `- Membership: ${account.membership.active ? `${account.membership.name} (${account.membership.plan})` : "Free"}`,
    `- Moderation: banned=${String(account.moderation.banned)}, renameRequired=${String(account.moderation.renameRequired)}`,
    ...(account.moderation.banReason ? [`- Ban reason: ${account.moderation.banReason}`] : []),
  ];
  return lines.join("\n");
}

function buildPlayerDebugPrompt(account: AdminAccountDetail): string {
  return [
    buildPlayerDebugSnapshot(account),
    "",
    "Investigate this player's state and help diagnose any issue they are hitting. Use the read-only `teams256-admin` MCP tools (`teams256_get_player_cards`, `teams256_get_player_predictor`, `teams256_list_feedback`, `teams256_list_audit`) if you need live cards, predictor, feedback, or audit details.",
  ].join("\n");
}

function resolveCardImageUrl(image: string | null): string | null {
  if (!image) return null;
  const trimmed = image.trim();
  if (!trimmed) return null;
  if (trimmed.startsWith("https://")) return trimmed;
  if (trimmed.startsWith("/")) return `${CARD_ARTWORK_ORIGIN}${trimmed}`;
  return null;
}

function isAccountSupporter(account: AdminAccountSummary): boolean {
  return (
    account.membership?.status === "active" ||
    account.membership?.status === "lifetime" ||
    account.membership?.active === true
  );
}

const CARD_TYPES = [
  { value: "icons", label: msg("Icons") },
  { value: "ucl-md1", label: msg("UCL MD1") },
  { value: "ucl-md2", label: msg("UCL MD2") },
  { value: "ucl-md3", label: msg("UCL MD3") },
  { value: "ucl-md4", label: msg("UCL MD4") },
  { value: "ucl-md5", label: msg("UCL MD5") },
  { value: "all", label: msg("All cards") },
] as const;

interface AccountListFetchState {
  readonly key: string;
  readonly accounts: ReadonlyArray<AdminAccountSummary>;
  readonly total: number;
  readonly hasMore: boolean;
  readonly error: string | null;
}

interface AccountDetailFetchState {
  readonly key: string;
  readonly account: AdminAccountDetail | null;
  readonly error: string | null;
}

export function TeamsAdminPlayersView(props: TeamsAdminPlayersViewProps) {
  const gt = useGT();
  const messages = useMessages();
  const navigate = useNavigate();
  const projects = useProjects();
  const handleNewThread = useNewThreadHandler();
  const launchProvider = useTeamsAdminLaunchProvider();
  const [searchInput, setSearchInput] = useState("");
  const [appliedSearch, setAppliedSearch] = useState("");
  const [segmentFilter, setSegmentFilter] = useState<PlayerSegmentFilter>("all");
  const [page, setPage] = useState(1);
  const [refreshTick, setRefreshTick] = useState(1);
  const [launchingThread, setLaunchingThread] = useState(false);
  const [listState, setListState] = useState<AccountListFetchState>({
    key: "",
    accounts: [],
    total: 0,
    hasMore: false,
    error: null,
  });

  const [selectedId, setSelectedId] = useState<string | null>(props.initialAccountId ?? null);
  const [consumedInitialId, setConsumedInitialId] = useState<string | null>(
    props.initialAccountId ?? null,
  );
  if (props.initialAccountId && props.initialAccountId !== consumedInitialId) {
    setConsumedInitialId(props.initialAccountId);
    setSelectedId(props.initialAccountId);
  }

  const [detailState, setDetailState] = useState<AccountDetailFetchState>({
    key: "",
    account: null,
    error: null,
  });
  const [subTab, setSubTab] = useState<PlayerSubTab>("balances");

  const listKey = `${appliedSearch}\0${page}\0${refreshTick}`;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- fetches paginated player accounts when search or page changes
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .listAccounts({ q: appliedSearch || undefined, page }, controller.signal)
      .then((response) => {
        setListState({
          key: listKey,
          accounts: response.accounts,
          total: response.total,
          hasMore: response.hasMore,
          error: null,
        });
      })
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setListState((current) => ({
          ...current,
          key: listKey,
          error: cause instanceof Error ? cause.message : gt`Could not load players.`,
        }));
      });
    return () => controller.abort();
  }, [appliedSearch, page, listKey, gt]);

  const listLoading = listState.key !== listKey;
  const { accounts, total, hasMore, error: listError } = listState;
  const visibleAccounts = accounts.filter((account) => {
    switch (segmentFilter) {
      case "banned":
        return account.banned;
      case "rename":
        return account.usernameChangeRequired;
      case "supporter":
        return isAccountSupporter(account);
      case "no_club":
        return account.club === null;
      default:
        return true;
    }
  });
  const activeSelectedId = selectedId ?? (!props.compact ? (visibleAccounts[0]?.id ?? null) : null);
  const detailKey = activeSelectedId ? `${activeSelectedId}\0${refreshTick}` : null;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- loads selected player's full profile and moderation/membership details
  useEffect(() => {
    if (!activeSelectedId || !detailKey) return;
    const controller = new AbortController();
    void teamsAdminClient
      .getAccount(activeSelectedId, controller.signal)
      .then(({ account }) => setDetailState({ key: detailKey, account, error: null }))
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setDetailState((current) => ({
          key: detailKey,
          account: current.account?.id === activeSelectedId ? current.account : null,
          error: cause instanceof Error ? cause.message : gt`Could not load player account.`,
        }));
      });
    return () => controller.abort();
  }, [activeSelectedId, detailKey, gt]);

  const detailLoading = detailKey !== null && detailState.key !== detailKey;
  const detail =
    activeSelectedId && detailState.account?.id === activeSelectedId ? detailState.account : null;
  const detailError = activeSelectedId && detailState.key === detailKey ? detailState.error : null;

  function handleAccountUpdated(updated: AdminAccountDetail) {
    setDetailState({ key: detailKey ?? "", account: updated, error: null });
    setListState((current) => ({
      ...current,
      accounts: current.accounts.map((entry) =>
        entry.id === updated.id
          ? {
              ...entry,
              coins: updated.coins,
              gems: updated.gems,
              gemVersion: updated.gemVersion,
              club: updated.club,
              banned: updated.banned,
              usernameChangeRequired: updated.usernameChangeRequired,
              membership: updated.membership,
            }
          : entry,
      ),
    }));
    props.onMutated();
  }

  function handleSearchSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setPage(1);
    setAppliedSearch(searchInput.trim());
  }

  async function handleCopySnapshot(account: AdminAccountDetail) {
    const text = buildPlayerDebugSnapshot(account);
    try {
      await navigator.clipboard.writeText(text);
      toastManager.add({
        type: "success",
        title: gt`Player snapshot copied`,
        description: gt`Copied @${account.username} debug summary to clipboard.`,
      });
    } catch {
      toastManager.add({
        type: "error",
        title: gt`Could not copy snapshot`,
      });
    }
  }

  async function handleDebugInThread(account: AdminAccountDetail) {
    const prompt = buildPlayerDebugPrompt(account);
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
      title: gt`Player debug draft ready`,
      description: gt`Loaded @${account.username} snapshot into a 256teams thread.`,
    });
  }

  const showDetailOnly = props.compact && selectedId !== null;
  const showListOnly = props.compact && selectedId === null;

  const listPane = (
    <div
      className={
        props.compact
          ? "flex min-h-0 flex-1 flex-col overflow-hidden"
          : "flex min-h-0 w-80 shrink-0 flex-col overflow-hidden border-r border-border/70"
      }
    >
      <div className="shrink-0 space-y-1.5 border-b border-border/70 px-2.5 py-2">
        <form onSubmit={handleSearchSubmit} className="flex items-center gap-1.5">
          <div className="min-w-0 flex-1">
            <Input
              size="compact"
              placeholder={gt`Username, email, or UUID…`}
              value={searchInput}
              onChange={(event) => setSearchInput(event.target.value)}
            />
          </div>
          <Button type="submit" size="icon-xs" variant="outline" aria-label={gt`Search players`}>
            <SearchIcon />
          </Button>
          <Button
            size="icon-xs"
            variant="ghost-muted"
            aria-label={gt`Refresh players`}
            onClick={() => setRefreshTick((tick) => tick + 1)}
            disabled={listLoading}
          >
            <RefreshCwIcon />
          </Button>
        </form>
        <div className="flex flex-wrap items-center gap-1">
          {PLAYER_SEGMENT_FILTERS.map((filter) => (
            <Button
              key={filter.value}
              size="xs"
              variant={segmentFilter === filter.value ? "secondary" : "ghost-muted"}
              onClick={() => setSegmentFilter(filter.value)}
            >
              {messages(filter.label)}
            </Button>
          ))}
        </div>
      </div>

      <div className="min-h-0 flex-1 overflow-y-auto overscroll-contain scrollbar-gutter-both">
        {listError ? (
          <div className="p-4 text-xs text-destructive-foreground">{listError}</div>
        ) : listLoading && accounts.length === 0 ? (
          <div className="flex justify-center p-10">
            <Spinner />
          </div>
        ) : visibleAccounts.length === 0 ? (
          <div className="p-8 text-center text-xs text-muted-foreground">
            <T>No players matched your search.</T>
          </div>
        ) : (
          <div className="divide-y divide-border/70">
            {visibleAccounts.map((account) => {
              const active = account.id === activeSelectedId;
              return (
                <button
                  key={account.id}
                  type="button"
                  onClick={() => setSelectedId(account.id)}
                  className={
                    active
                      ? "flex w-full flex-col gap-1 bg-accent/60 px-3 py-2.5 text-left"
                      : "flex w-full flex-col gap-1 px-3 py-2.5 text-left transition-colors hover:bg-accent/35"
                  }
                >
                  <div className="flex items-center gap-1.5">
                    <span className="truncate text-xs font-medium text-foreground">
                      {account.username}
                    </span>
                    {account.banned ? (
                      <Badge variant="error" size="sm">
                        <T>Banned</T>
                      </Badge>
                    ) : null}
                    {account.usernameChangeRequired ? (
                      <Badge variant="warning" size="sm">
                        <T>Rename</T>
                      </Badge>
                    ) : null}
                    {account.membership?.status === "active" ||
                    account.membership?.status === "lifetime" ||
                    account.membership?.active ? (
                      <Badge variant="success" size="sm">
                        {account.membership.plan}
                      </Badge>
                    ) : null}
                  </div>
                  {account.email ? (
                    <div className="truncate text-2xs text-muted-foreground">{account.email}</div>
                  ) : null}
                  <div className="flex flex-wrap items-center gap-x-3 text-2xs text-muted-foreground tabular-nums">
                    <span>{gt`${formatCompactNumber(account.coins)} coins`}</span>
                    <span>{gt`${formatCompactNumber(account.gems)} gems`}</span>
                    {account.club?.name ? (
                      <span className="truncate">{account.club.name}</span>
                    ) : null}
                  </div>
                </button>
              );
            })}
          </div>
        )}
      </div>

      <div className="flex items-center justify-between border-t border-border/70 px-3 py-2 text-xs text-muted-foreground">
        <span className="tabular-nums">{gt`${total} players · p.${page}`}</span>
        <div className="flex items-center gap-1">
          <Button
            size="xs"
            variant="outline"
            disabled={page <= 1 || listLoading}
            onClick={() => setPage((current) => Math.max(1, current - 1))}
          >
            <T>Prev</T>
          </Button>
          <Button
            size="xs"
            variant="outline"
            disabled={!hasMore || listLoading}
            onClick={() => setPage((current) => current + 1)}
          >
            <T>Next</T>
          </Button>
        </div>
      </div>
    </div>
  );

  const subTabs: ReadonlyArray<{
    readonly id: PlayerSubTab;
    readonly label: string;
    readonly icon: typeof CoinsIcon;
  }> = [
    { id: "balances", label: gt`Balances`, icon: CoinsIcon },
    { id: "membership", label: gt`Membership`, icon: CrownIcon },
    { id: "moderation", label: gt`Moderation`, icon: ShieldAlertIcon },
    { id: "cards", label: gt`Cards`, icon: GiftIcon },
    { id: "achievements", label: gt`Achievements`, icon: AwardIcon },
    { id: "predictor", label: gt`Predictor`, icon: TargetIcon },
    { id: "feedback", label: gt`Feedback`, icon: MessageSquareWarningIcon },
  ];

  const detailPane = (
    <div className="flex min-h-0 flex-1 flex-col overflow-hidden">
      {props.compact ? (
        <div className="flex items-center gap-2 border-b border-border/70 px-3 py-2">
          <Button size="xs" variant="ghost-muted" onClick={() => setSelectedId(null)}>
            <ArrowLeftIcon />
            <span>
              <T>Back to players</T>
            </span>
          </Button>
        </div>
      ) : null}

      {detailLoading && !detail ? (
        <div className="flex flex-1 items-center justify-center p-8">
          <Spinner />
        </div>
      ) : detailError ? (
        <div className="p-6 text-xs text-destructive-foreground">{detailError}</div>
      ) : !detail ? (
        <div className="flex flex-1 items-center justify-center p-8 text-xs text-muted-foreground">
          <T>Select a player to inspect balances, membership, moderation, cards, or predictor.</T>
        </div>
      ) : (
        <div className="flex min-h-0 flex-1 flex-col overflow-hidden">
          <div className="shrink-0 space-y-2 border-b border-border/70 px-3.5 py-2.5">
            <div className="flex flex-wrap items-start justify-between gap-2">
              <div className="min-w-0 flex-1">
                <div className="flex flex-wrap items-center gap-1.5">
                  <h3 className="text-sm font-semibold text-foreground">{detail.username}</h3>
                  {detail.moderation.banned ? (
                    <Badge variant="error" size="sm">
                      <T>Banned</T>
                    </Badge>
                  ) : null}
                  {detail.moderation.renameRequired ? (
                    <Badge variant="warning" size="sm">
                      <T>Rename required</T>
                    </Badge>
                  ) : null}
                  <Badge variant={detail.membership.active ? "success" : "outline"} size="sm">
                    {detail.membership.active ? detail.membership.name : gt`Free`}
                  </Badge>
                </div>
                <div className="mt-0.5 flex flex-wrap gap-x-2 text-xs text-muted-foreground">
                  {detail.email ? <span>{detail.email}</span> : null}
                  <span>{gt`Joined ${formatShortDateTime(detail.createdAt)}`}</span>
                </div>
                <div className="mt-0.5 font-mono text-2xs text-muted-foreground">{detail.id}</div>
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                <Button
                  size="xs"
                  variant="default"
                  disabled={launchingThread}
                  onClick={() => void handleDebugInThread(detail)}
                >
                  {launchingThread ? <Spinner /> : <MessageSquarePlusIcon />}
                  <span>
                    <T>Debug in thread</T>
                  </span>
                </Button>
                <Button size="xs" variant="outline" onClick={() => void handleCopySnapshot(detail)}>
                  <CopyIcon />
                  <span>
                    <T>Copy snapshot</T>
                  </span>
                </Button>
                <Button
                  size="xs"
                  variant="ghost-muted"
                  onClick={() => props.onOpenAudit(detail.id)}
                >
                  <HistoryIcon />
                  <span>
                    <T>Audit</T>
                  </span>
                </Button>
                <Button
                  size="icon-xs"
                  variant="ghost-muted"
                  aria-label={gt`Refresh player`}
                  onClick={() => setRefreshTick((tick) => tick + 1)}
                >
                  <RefreshCwIcon />
                </Button>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-2 sm:grid-cols-4">
              <div className="rounded-md border border-border/70 bg-muted/35 px-2.5 py-1.5">
                <div className="text-3xs uppercase tracking-wider text-muted-foreground">
                  <T>Coins</T>
                </div>
                <div className="text-sm font-semibold text-foreground tabular-nums">
                  {formatCompactNumber(detail.coins)}
                </div>
              </div>
              <div className="rounded-md border border-border/70 bg-muted/35 px-2.5 py-1.5">
                <div className="text-3xs uppercase tracking-wider text-muted-foreground">
                  <T>Gems</T>
                </div>
                <div className="text-sm font-semibold text-foreground tabular-nums">
                  {formatCompactNumber(detail.gems)}
                </div>
              </div>
              <div className="rounded-md border border-border/70 bg-muted/35 px-2.5 py-1.5">
                <div className="text-3xs uppercase tracking-wider text-muted-foreground">
                  <T>Club money</T>
                </div>
                <div className="text-sm font-semibold text-foreground tabular-nums">
                  {detail.club ? formatCompactNumber(detail.club.money) : "-"}
                </div>
              </div>
              <div className="rounded-md border border-border/70 bg-muted/35 px-2.5 py-1.5">
                <div className="text-3xs uppercase tracking-wider text-muted-foreground">
                  <T>Club</T>
                </div>
                <div className="truncate text-xs font-medium text-foreground">
                  {detail.club
                    ? gt`${detail.club.name ?? gt`Club`} (Lv.${detail.club.level ?? 1})`
                    : gt`No club`}
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-1">
              {subTabs.map((tab) => {
                const Icon = tab.icon;
                return (
                  <Button
                    key={tab.id}
                    size="xs"
                    variant={subTab === tab.id ? "secondary" : "ghost-muted"}
                    onClick={() => setSubTab(tab.id)}
                  >
                    <Icon />
                    <span>{tab.label}</span>
                  </Button>
                );
              })}
            </div>
          </div>

          <div className="min-h-0 flex-1 overflow-y-auto overscroll-contain scrollbar-gutter-both p-3.5">
            <div className="mx-auto max-w-6xl">
              {subTab === "balances" ? (
                <PlayerBalancesSection account={detail} onUpdated={handleAccountUpdated} />
              ) : subTab === "membership" ? (
                <PlayerMembershipSection account={detail} onUpdated={handleAccountUpdated} />
              ) : subTab === "moderation" ? (
                <PlayerModerationSection account={detail} onUpdated={handleAccountUpdated} />
              ) : subTab === "cards" ? (
                <PlayerCardsSection account={detail} onUpdated={handleAccountUpdated} />
              ) : subTab === "achievements" ? (
                <PlayerAchievementsSection account={detail} onMutated={props.onMutated} />
              ) : subTab === "predictor" ? (
                <PlayerPredictorSection account={detail} onMutated={props.onMutated} />
              ) : (
                <PlayerFeedbackSection account={detail} onOpenFeedback={props.onOpenFeedback} />
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );

  return (
    <div className="flex min-h-0 flex-1 overflow-hidden">
      {showDetailOnly ? null : listPane}
      {showListOnly ? null : detailPane}
    </div>
  );
}

function PlayerBalancesSection({
  account,
  onUpdated,
}: {
  readonly account: AdminAccountDetail;
  readonly onUpdated: (account: AdminAccountDetail) => void;
}) {
  const gt = useGT();
  const [currency, setCurrency] = useState<"coins" | "gems" | "club_money">("coins");
  const [deltaInput, setDeltaInput] = useState("");
  const [reason, setReason] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);

  const currentBalance =
    currency === "club_money"
      ? (account.club?.money ?? 0)
      : currency === "gems"
        ? account.gems
        : account.coins;
  const expectedVersion =
    currency === "club_money"
      ? (account.club?.version ?? null)
      : currency === "gems"
        ? account.gemVersion
        : null;
  const parsedDelta = Number.parseInt(deltaInput.trim(), 10);
  const deltaValid = Number.isSafeInteger(parsedDelta) && parsedDelta !== 0;

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!deltaValid) {
      setError(gt`Enter a non-zero whole number (positive to credit, negative to debit).`);
      return;
    }
    if (currency === "club_money" && !account.club) {
      setError(gt`This player has not created a club yet.`);
      return;
    }
    if (reason.trim().length < 3) {
      setError(gt`Add a reason (at least 3 characters).`);
      return;
    }
    setBusy(true);
    setError(null);
    setNotice(null);
    try {
      const response = await teamsAdminClient.adjustBalance(account.id, {
        currency,
        delta: parsedDelta,
        expectedBalance: currentBalance,
        expectedVersion,
        commandId: newCommandId(),
        reason: reason.trim(),
      });
      onUpdated(response.account);
      setDeltaInput("");
      setReason("");
      setNotice(gt`Updated ${currency} by ${parsedDelta > 0 ? `+${parsedDelta}` : parsedDelta}.`);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : gt`Could not adjust balance.`);
    }
    setBusy(false);
  }

  return (
    <form
      onSubmit={(event) => void handleSubmit(event)}
      className="space-y-3 rounded-lg border border-border bg-card p-4"
    >
      <div>
        <h4 className="text-sm font-medium text-foreground">
          <T>Adjust balance</T>
        </h4>
        <p className="text-xs text-muted-foreground">
          <T>Credit or debit coins, gems, or Club World money with optimistic version guards.</T>
        </p>
      </div>

      <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
        <div className="space-y-1">
          <span className="text-2xs font-medium text-muted-foreground">
            <T>Currency</T>
          </span>
          <Select
            value={currency}
            onValueChange={(value) => {
              if (value) setCurrency(value as "coins" | "gems" | "club_money");
            }}
          >
            <SelectTrigger size="sm">
              <SelectValue />
            </SelectTrigger>
            <SelectPopup>
              <SelectItem value="coins">
                <T>Coins</T>
              </SelectItem>
              <SelectItem value="gems">
                <T>Gems</T>
              </SelectItem>
              <SelectItem value="club_money" disabled={!account.club}>
                <T>Club World money</T>
              </SelectItem>
            </SelectPopup>
          </Select>
        </div>

        <div className="space-y-1">
          <span className="text-2xs font-medium text-muted-foreground">
            <T>Delta (e.g. 500 or -100)</T>
          </span>
          <Input
            size="sm"
            font="mono"
            type="number"
            placeholder={gt`+500 or -100`}
            value={deltaInput}
            onChange={(event) => setDeltaInput(event.target.value)}
            disabled={busy}
          />
        </div>
      </div>

      {deltaValid ? (
        <div className="rounded-md border border-border/70 bg-muted/35 px-3 py-2 text-xs text-muted-foreground tabular-nums">
          {gt`Resulting balance: ${formatCompactNumber(currentBalance)} → ${formatCompactNumber(currentBalance + parsedDelta)}`}
        </div>
      ) : null}

      <div className="space-y-1">
        <span className="text-2xs font-medium text-muted-foreground">
          <T>Audit reason (3-600 chars)</T>
        </span>
        <Input
          size="sm"
          placeholder={gt`Compensation for bug report / tournament prize`}
          value={reason}
          onChange={(event) => setReason(event.target.value)}
          disabled={busy}
        />
      </div>

      {error ? <p className="text-xs text-destructive-foreground">{error}</p> : null}
      {notice ? <p className="text-xs text-success-foreground">{notice}</p> : null}

      <div className="flex justify-end">
        <Button type="submit" size="sm" disabled={busy}>
          {busy ? <Spinner /> : null}
          <span>
            <T>Apply balance change</T>
          </span>
        </Button>
      </div>
    </form>
  );
}

function PlayerMembershipSection({
  account,
  onUpdated,
}: {
  readonly account: AdminAccountDetail;
  readonly onUpdated: (account: AdminAccountDetail) => void;
}) {
  const gt = useGT();
  const [plan, setPlan] = useState<"adfree" | "plus">("plus");
  const [duration, setDuration] = useState<"30" | "90" | "365" | "lifetime">("30");
  const [reason, setReason] = useState("");
  const [busy, setBusy] = useState<"grant" | "revoke" | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);

  async function handleGrant(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setBusy("grant");
    setError(null);
    setNotice(null);
    try {
      const response = await teamsAdminClient.adjustMembership(account.id, {
        operation: "grant",
        plan,
        duration,
        expectedVersion: account.membershipGrant?.version ?? 0,
        commandId: newCommandId(),
        reason: reason.trim().length >= 3 ? reason.trim() : "Membership gift",
      });
      onUpdated(response.account);
      setReason("");
      setNotice(gt`Granted ${plan === "plus" ? "256 Supporter" : "Ad-free"} access.`);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : gt`Could not grant membership.`);
    }
    setBusy(null);
  }

  async function handleRevoke() {
    if (reason.trim().length < 3) {
      setError(gt`Enter a reason (at least 3 characters) before revoking gifted access.`);
      return;
    }
    setBusy("revoke");
    setError(null);
    setNotice(null);
    try {
      const response = await teamsAdminClient.adjustMembership(account.id, {
        operation: "revoke",
        expectedVersion: account.membershipGrant?.version ?? 0,
        commandId: newCommandId(),
        reason: reason.trim(),
      });
      onUpdated(response.account);
      setReason("");
      setNotice(gt`Revoked gifted membership.`);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : gt`Could not revoke gifted membership.`);
    }
    setBusy(null);
  }

  return (
    <div className="space-y-4">
      <div className="rounded-lg border border-border bg-card p-4">
        <h4 className="text-sm font-medium text-foreground">
          <T>Current entitlements</T>
        </h4>
        <div className="mt-2.5 grid grid-cols-1 gap-2 sm:grid-cols-2">
          <div className="rounded-md border border-border/70 bg-muted/35 p-2.5 text-xs">
            <div className="text-muted-foreground">
              <T>Paid billing</T>
            </div>
            <div className="mt-1 font-medium text-foreground">
              {account.paidMembership
                ? `${account.paidMembership.name} (${account.paidMembership.status})`
                : gt`None`}
            </div>
            {account.paidMembership?.expiresAt ? (
              <div className="mt-0.5 text-2xs text-muted-foreground">
                {gt`Period ends ${formatShortDateTime(account.paidMembership.expiresAt)}`}
              </div>
            ) : null}
          </div>

          <div className="rounded-md border border-border/70 bg-muted/35 p-2.5 text-xs">
            <div className="text-muted-foreground">
              <T>Owner gift</T>
            </div>
            <div className="mt-1 font-medium text-foreground">
              {account.membershipGrant
                ? `${account.membershipGrant.name} (${account.membershipGrant.status})`
                : gt`None`}
            </div>
            <div className="mt-0.5 text-2xs text-muted-foreground">
              {account.membershipGrant?.active
                ? account.membershipGrant.expiresAt
                  ? gt`Expires ${formatShortDateTime(account.membershipGrant.expiresAt)}`
                  : gt`Lifetime`
                : gt`v${account.membershipGrant?.version ?? 0}`}
            </div>
          </div>
        </div>
      </div>

      <form
        onSubmit={(event) => void handleGrant(event)}
        className="space-y-3 rounded-lg border border-border bg-card p-4"
      >
        <h4 className="text-sm font-medium text-foreground">
          <T>Gift or revoke access</T>
        </h4>
        <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
          <div className="space-y-1">
            <span className="text-2xs font-medium text-muted-foreground">
              <T>Plan</T>
            </span>
            <Select
              value={plan}
              onValueChange={(value) => {
                if (value) setPlan(value as "adfree" | "plus");
              }}
            >
              <SelectTrigger size="sm">
                <SelectValue />
              </SelectTrigger>
              <SelectPopup>
                <SelectItem value="plus">
                  <T>256 Supporter</T>
                </SelectItem>
                <SelectItem value="adfree">
                  <T>Ad-free</T>
                </SelectItem>
              </SelectPopup>
            </Select>
          </div>
          <div className="space-y-1">
            <span className="text-2xs font-medium text-muted-foreground">
              <T>Duration</T>
            </span>
            <Select
              value={duration}
              onValueChange={(value) => {
                if (value) setDuration(value as "30" | "90" | "365" | "lifetime");
              }}
            >
              <SelectTrigger size="sm">
                <SelectValue />
              </SelectTrigger>
              <SelectPopup>
                <SelectItem value="30">
                  <T>30 days</T>
                </SelectItem>
                <SelectItem value="90">
                  <T>90 days</T>
                </SelectItem>
                <SelectItem value="365">
                  <T>365 days</T>
                </SelectItem>
                <SelectItem value="lifetime">
                  <T>Lifetime</T>
                </SelectItem>
              </SelectPopup>
            </Select>
          </div>
        </div>

        <div className="space-y-1">
          <span className="text-2xs font-medium text-muted-foreground">
            <T>Audit reason</T>
          </span>
          <Input
            size="sm"
            placeholder={gt`Community giveaway / bug bounty (required for revoke)`}
            value={reason}
            onChange={(event) => setReason(event.target.value)}
            disabled={busy !== null}
          />
        </div>

        {error ? <p className="text-xs text-destructive-foreground">{error}</p> : null}
        {notice ? <p className="text-xs text-success-foreground">{notice}</p> : null}

        <div className="flex flex-wrap items-center justify-end gap-2">
          {account.membershipGrant?.active ? (
            <Button
              type="button"
              size="sm"
              variant="destructive-outline"
              disabled={busy !== null}
              onClick={() => void handleRevoke()}
            >
              {busy === "revoke" ? <Spinner /> : null}
              <span>
                <T>Revoke gift</T>
              </span>
            </Button>
          ) : null}
          <Button type="submit" size="sm" disabled={busy !== null}>
            {busy === "grant" ? <Spinner /> : null}
            <span>
              <T>Grant membership</T>
            </span>
          </Button>
        </div>
      </form>
    </div>
  );
}

function PlayerModerationSection({
  account,
  onUpdated,
}: {
  readonly account: AdminAccountDetail;
  readonly onUpdated: (account: AdminAccountDetail) => void;
}) {
  const gt = useGT();
  const [banReason, setBanReason] = useState("");
  const [confirmBan, setConfirmBan] = useState(false);
  const [renameMessage, setRenameMessage] = useState("");
  const [renameReason, setRenameReason] = useState("");
  const [busy, setBusy] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);

  async function runModeration(
    operation: "ban" | "unban" | "require_rename" | "cancel_rename",
    reasonText: string,
    extra?: { readonly confirmBan?: boolean; readonly message?: string },
  ) {
    if (reasonText.trim().length < 3) {
      setError(gt`Add an audit reason (at least 3 characters).`);
      return;
    }
    setBusy(operation);
    setError(null);
    setNotice(null);
    try {
      const response = await teamsAdminClient.adjustModeration(account.id, {
        operation,
        expectedVersion: account.moderation.version,
        expectedUsername: account.username,
        commandId: newCommandId(),
        reason: reasonText.trim(),
        ...extra,
      });
      onUpdated(response.account);
      setBanReason("");
      setConfirmBan(false);
      setRenameReason("");
      setNotice(gt`Applied moderation action (${operation.replace("_", " ")}).`);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : gt`Moderation action failed.`);
    }
    setBusy(null);
  }

  return (
    <div className="space-y-4">
      {error ? (
        <div className="rounded-lg border border-destructive/30 bg-destructive/10 px-3 py-2 text-xs text-destructive-foreground">
          {error}
        </div>
      ) : null}
      {notice ? (
        <div className="rounded-lg border border-border bg-muted/40 px-3 py-2 text-xs text-success-foreground">
          {notice}
        </div>
      ) : null}

      <div className="space-y-3 rounded-lg border border-border bg-card p-4">
        <div className="flex items-center justify-between gap-2">
          <div>
            <h4 className="text-sm font-medium text-foreground">
              <T>Account access ban</T>
            </h4>
            <p className="text-xs text-muted-foreground">
              {account.moderation.banned
                ? gt`Banned ${formatShortDateTime(account.moderation.bannedAt)}: ${account.moderation.banReason ?? "-"}`
                : gt`Banning signs the player out and blocks login.`}
            </p>
          </div>
          <Badge variant={account.moderation.banned ? "error" : "outline"} size="sm">
            {account.moderation.banned ? <T>Banned</T> : <T>Active</T>}
          </Badge>
        </div>

        <Input
          size="sm"
          placeholder={gt`Audit reason for ban / unban (min 3 chars)`}
          value={banReason}
          onChange={(event) => setBanReason(event.target.value)}
          disabled={busy !== null}
        />

        {!account.moderation.banned ? (
          <div className="flex items-center justify-between gap-2 rounded-md border border-border/70 bg-muted/35 px-3 py-2">
            <span className="text-xs text-muted-foreground">
              <T>Confirm banning and signing out this player</T>
            </span>
            <Switch size="sm" checked={confirmBan} onCheckedChange={setConfirmBan} />
          </div>
        ) : null}

        <div className="flex justify-end">
          {account.moderation.banned ? (
            <Button
              size="sm"
              variant="outline"
              disabled={busy !== null}
              onClick={() => void runModeration("unban", banReason)}
            >
              {busy === "unban" ? <Spinner /> : null}
              <span>
                <T>Lift ban</T>
              </span>
            </Button>
          ) : (
            <Button
              size="sm"
              variant="destructive"
              disabled={busy !== null || !confirmBan}
              onClick={() => void runModeration("ban", banReason, { confirmBan: true })}
            >
              {busy === "ban" ? <Spinner /> : <BanIcon />}
              <span>
                <T>Ban player</T>
              </span>
            </Button>
          )}
        </div>
      </div>

      <div className="space-y-3 rounded-lg border border-border bg-card p-4">
        <div className="flex items-center justify-between gap-2">
          <div>
            <h4 className="text-sm font-medium text-foreground">
              <T>Forced username change</T>
            </h4>
            <p className="text-xs text-muted-foreground">
              {account.moderation.blockedFragment
                ? gt`Username matches blocked rule "${account.moderation.blockedFragment}".`
                : account.moderation.forcedRename
                  ? gt`Required since ${formatShortDateTime(account.moderation.requiredAt)}.`
                  : gt`Require this player to choose a new username on their next visit.`}
            </p>
          </div>
          <Badge variant={account.moderation.renameRequired ? "warning" : "outline"} size="sm">
            {account.moderation.renameRequired ? <T>Required</T> : <T>None</T>}
          </Badge>
        </div>

        <Input
          size="sm"
          placeholder={gt`Optional warning shown to player (max 280 chars)`}
          value={renameMessage}
          onChange={(event) => setRenameMessage(event.target.value)}
          disabled={busy !== null}
        />
        <Input
          size="sm"
          placeholder={gt`Audit reason (min 3 chars)`}
          value={renameReason}
          onChange={(event) => setRenameReason(event.target.value)}
          disabled={busy !== null}
        />

        <div className="flex flex-wrap justify-end gap-2">
          {account.moderation.forcedRename ? (
            <Button
              size="sm"
              variant="outline"
              disabled={busy !== null}
              onClick={() => void runModeration("cancel_rename", renameReason)}
            >
              {busy === "cancel_rename" ? <Spinner /> : null}
              <span>
                <T>Cancel forced rename</T>
              </span>
            </Button>
          ) : null}
          <Button
            size="sm"
            variant="warning-outline"
            disabled={busy !== null}
            onClick={() => {
              const trimmedMessage = renameMessage.trim();
              void runModeration(
                "require_rename",
                renameReason,
                trimmedMessage ? { message: trimmedMessage } : undefined,
              );
            }}
          >
            {busy === "require_rename" ? <Spinner /> : null}
            <span>
              <T>Require rename</T>
            </span>
          </Button>
        </div>
      </div>
    </div>
  );
}

interface CardsFetchState {
  readonly key: string;
  readonly cards: ReadonlyArray<AdminCardCatalogueItem>;
  readonly clubVersion: number | null;
  readonly hasMore: boolean;
  readonly error: string | null;
}

function PlayerCardsSection({
  account,
  onUpdated,
}: {
  readonly account: AdminAccountDetail;
  readonly onUpdated: (account: AdminAccountDetail) => void;
}) {
  const gt = useGT();
  const messages = useMessages();
  const [cardType, setCardType] = useState("icons");
  const [searchInput, setSearchInput] = useState("");
  const [appliedSearch, setAppliedSearch] = useState("");
  const [page, setPage] = useState(1);
  const [refreshTick, setRefreshTick] = useState(1);
  const [fetchState, setFetchState] = useState<CardsFetchState>({
    key: "",
    cards: [],
    clubVersion: account.club?.version ?? null,
    hasMore: false,
    error: null,
  });
  const [actionError, setActionError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);
  const [quantity, setQuantity] = useState("1");
  const [loanDays, setLoanDays] = useState("7");
  const [reason, setReason] = useState("");
  const [busyCardId, setBusyCardId] = useState<string | null>(null);

  const requestKey = `${account.id}\0${cardType}\0${appliedSearch}\0${page}\0${refreshTick}`;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- loads giftable Club World cards with ownership counts for this player
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .listAccountCards(
        account.id,
        { type: cardType, q: appliedSearch || undefined, page },
        controller.signal,
      )
      .then((response) => {
        setFetchState({
          key: requestKey,
          cards: response.cards,
          hasMore: response.hasMore,
          clubVersion: response.clubVersion,
          error: null,
        });
      })
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setFetchState((current) => ({
          ...current,
          key: requestKey,
          error: cause instanceof Error ? cause.message : gt`Could not load card catalogue.`,
        }));
      });
    return () => controller.abort();
  }, [account.id, cardType, appliedSearch, page, requestKey, gt]);

  const loading = fetchState.key !== requestKey;
  const { cards, hasMore, clubVersion } = fetchState;
  const error = actionError ?? fetchState.error;

  async function deliverCard(card: AdminCardCatalogueItem, mode: "gift" | "loan") {
    const expectedVersion = clubVersion ?? account.club?.version ?? null;
    if (expectedVersion === null) {
      setActionError(gt`This player needs to create their Club World club first.`);
      return;
    }
    const qty = Number.parseInt(quantity, 10);
    const days = Number.parseInt(loanDays, 10);
    if (!Number.isSafeInteger(qty) || qty < 1 || qty > 10) {
      setActionError(gt`Quantity must be between 1 and 10.`);
      return;
    }
    if (mode === "loan" && (!Number.isSafeInteger(days) || days < 1 || days > 3650)) {
      setActionError(gt`Loan duration must be between 1 and 3,650 days.`);
      return;
    }
    setBusyCardId(`${mode}:${card.id}`);
    setActionError(null);
    setNotice(null);
    try {
      const response =
        mode === "loan"
          ? await teamsAdminClient.loanCard(account.id, {
              editionId: card.id,
              quantity: qty,
              delivery: "loan",
              durationDays: days,
              expectedVersion,
              commandId: newCommandId(),
              reason: reason.trim().length >= 3 ? reason.trim() : "Club World card loan",
            })
          : await teamsAdminClient.giftCard(account.id, {
              editionId: card.id,
              quantity: qty,
              expectedVersion,
              commandId: newCommandId(),
              reason: reason.trim().length >= 3 ? reason.trim() : "Club World card gift",
            });
      onUpdated(response.account);
      setRefreshTick((tick) => tick + 1);
      setNotice(
        mode === "loan"
          ? gt`Loaned ${qty}× ${card.name} (${days}d).`
          : gt`Gifted ${qty}× ${card.name} permanently.`,
      );
    } catch (cause) {
      setActionError(cause instanceof Error ? cause.message : gt`Could not deliver card.`);
    }
    setBusyCardId(null);
  }

  return (
    <div className="space-y-3">
      <div className="space-y-2.5 rounded-lg border border-border bg-card p-3.5">
        <div className="flex flex-wrap items-center gap-1">
          {CARD_TYPES.map((entry) => (
            <Button
              key={entry.value}
              size="xs"
              variant={cardType === entry.value ? "secondary" : "ghost-muted"}
              onClick={() => {
                setCardType(entry.value);
                setPage(1);
              }}
            >
              {messages(entry.label)}
            </Button>
          ))}
        </div>

        <form
          onSubmit={(event) => {
            event.preventDefault();
            setPage(1);
            setAppliedSearch(searchInput.trim());
          }}
          className="grid grid-cols-1 gap-2 sm:grid-cols-[1fr_72px_84px_1fr_auto]"
        >
          <Input
            size="compact"
            placeholder={gt`Search player, club, position…`}
            value={searchInput}
            onChange={(event) => setSearchInput(event.target.value)}
          />
          <Input
            size="compact"
            type="number"
            font="mono"
            placeholder={gt`Qty`}
            value={quantity}
            onChange={(event) => setQuantity(event.target.value)}
          />
          <Input
            size="compact"
            type="number"
            font="mono"
            placeholder={gt`Loan d`}
            value={loanDays}
            onChange={(event) => setLoanDays(event.target.value)}
          />
          <Input
            size="compact"
            placeholder={gt`Audit reason (optional)`}
            value={reason}
            onChange={(event) => setReason(event.target.value)}
          />
          <Button type="submit" size="compact" variant="outline">
            <SearchIcon />
          </Button>
        </form>

        {!account.club ? (
          <p className="text-xs text-muted-foreground">
            <T>This player has not created a Club World club yet, so cards cannot be delivered.</T>
          </p>
        ) : null}
        {error ? <p className="text-xs text-destructive-foreground">{error}</p> : null}
        {notice ? <p className="text-xs text-success-foreground">{notice}</p> : null}
      </div>

      <div className="divide-y divide-border/70 rounded-lg border border-border bg-card">
        {loading && cards.length === 0 ? (
          <div className="flex justify-center p-8">
            <Spinner />
          </div>
        ) : cards.length === 0 ? (
          <div className="p-6 text-center text-xs text-muted-foreground">
            <T>No cards matched this filter.</T>
          </div>
        ) : (
          cards.map((card) => {
            const imageUrl = resolveCardImageUrl(card.image);
            return (
              <div
                key={card.id}
                className="flex flex-wrap items-center justify-between gap-2.5 px-3.5 py-2"
              >
                <div className="flex min-w-0 flex-1 items-center gap-2.5">
                  {imageUrl ? (
                    <img
                      src={imageUrl}
                      alt={card.name}
                      loading="lazy"
                      className="h-11 w-8 shrink-0 rounded border border-border/70 bg-muted/40 object-cover"
                    />
                  ) : null}
                  <div className="min-w-0 flex-1">
                    <div className="flex flex-wrap items-center gap-1.5">
                      <Badge variant="secondary" size="sm">
                        {card.overall}
                      </Badge>
                      <span className="truncate text-xs font-medium text-foreground">
                        {card.name}
                      </span>
                      <Badge variant="outline" size="sm">
                        {card.position}
                      </Badge>
                      {card.owned > 0 ? (
                        <Badge variant="success" size="sm">
                          {gt`Owned ${card.owned}`}
                        </Badge>
                      ) : null}
                      {card.loanQuantity > 0 ? (
                        <Badge variant="info" size="sm">
                          {gt`Loan ${card.loanQuantity}`}
                        </Badge>
                      ) : null}
                    </div>
                    <div className="mt-0.5 truncate text-2xs text-muted-foreground">
                      {card.club}
                    </div>
                  </div>
                </div>
                <div className="flex shrink-0 items-center gap-1">
                  <Button
                    size="xs"
                    variant="outline"
                    disabled={!account.club || busyCardId !== null}
                    onClick={() => void deliverCard(card, "gift")}
                  >
                    {busyCardId === `gift:${card.id}` ? <Spinner /> : null}
                    <span>
                      <T>Gift</T>
                    </span>
                  </Button>
                  <Button
                    size="xs"
                    variant="ghost-muted"
                    disabled={!account.club || busyCardId !== null}
                    onClick={() => void deliverCard(card, "loan")}
                  >
                    {busyCardId === `loan:${card.id}` ? <Spinner /> : null}
                    <span>
                      <T>Loan</T>
                    </span>
                  </Button>
                </div>
              </div>
            );
          })
        )}
      </div>

      <div className="flex items-center justify-between text-xs text-muted-foreground">
        <span className="tabular-nums">{gt`Page ${page}`}</span>
        <div className="flex items-center gap-1">
          <Button
            size="xs"
            variant="outline"
            disabled={page <= 1 || loading}
            onClick={() => setPage((current) => Math.max(1, current - 1))}
          >
            <T>Prev</T>
          </Button>
          <Button
            size="xs"
            variant="outline"
            disabled={!hasMore || loading}
            onClick={() => setPage((current) => current + 1)}
          >
            <T>Next</T>
          </Button>
        </div>
      </div>
    </div>
  );
}

interface AchievementsFetchState {
  readonly key: string;
  readonly teams: ReadonlyArray<AchievementTeamProgress>;
  readonly error: string | null;
}

function PlayerAchievementsSection({
  account,
  onMutated,
}: {
  readonly account: AdminAccountDetail;
  readonly onMutated: () => void;
}) {
  const gt = useGT();
  const [groups, setGroups] = useState<ReadonlyArray<AchievementGroupSummary>>([]);
  const [scope, setScope] = useState("");
  const [fetchState, setFetchState] = useState<AchievementsFetchState>({
    key: "",
    teams: [],
    error: null,
  });
  const [filter, setFilter] = useState("");
  const [reason, setReason] = useState("");
  const [busyKey, setBusyKey] = useState<string | null>(null);
  const [actionError, setActionError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- loads achievement scope catalogue once
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .listAchievementGroups(controller.signal)
      .then((response) => {
        setGroups(response.groups);
        if (response.groups[0]) setScope((current) => current || response.groups[0]!.scope);
      })
      .catch((cause) => {
        if (!controller.signal.aborted) {
          setActionError(
            cause instanceof Error ? cause.message : gt`Could not load achievement groups.`,
          );
        }
      });
    return () => controller.abort();
  }, [gt]);

  const progressKey = scope ? `${account.id}\0${scope}` : null;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- loads player achievement progress whenever scope or account changes
  useEffect(() => {
    if (!scope || !progressKey) return;
    const controller = new AbortController();
    void teamsAdminClient
      .getAccountAchievements(account.id, scope, controller.signal)
      .then((response) =>
        setFetchState({ key: progressKey, teams: response.achievement.teams, error: null }),
      )
      .catch((cause) => {
        if (!controller.signal.aborted) {
          setFetchState((current) => ({
            ...current,
            key: progressKey,
            error:
              cause instanceof Error ? cause.message : gt`Could not load achievement progress.`,
          }));
        }
      });
    return () => controller.abort();
  }, [account.id, scope, progressKey, gt]);

  const loading = progressKey === null || fetchState.key !== progressKey;
  const teams = fetchState.teams;
  const error = actionError ?? fetchState.error;

  async function runOperation(
    team: AchievementTeamProgress,
    operation: "grant" | "revoke" | "restore",
  ) {
    const key = achievementTeamKey(team);
    const auditReason =
      reason.trim().length >= 3
        ? reason.trim()
        : `Achievement ${operation} (${scope}: ${team.teamName})`;
    setBusyKey(`${operation}:${key}`);
    setActionError(null);
    setNotice(null);
    try {
      const response = await teamsAdminClient.adjustAchievement(account.id, {
        scope,
        teamKey: key,
        operation,
        expectedUpdatedAt: team.adminOverrideUpdatedAt ?? 0,
        commandId: newCommandId(),
        reason: auditReason,
      });
      setFetchState({ key: progressKey ?? "", teams: response.achievement.teams, error: null });
      setNotice(gt`Applied ${operation} to ${team.teamName}.`);
      onMutated();
    } catch (cause) {
      setActionError(cause instanceof Error ? cause.message : gt`Could not update achievement.`);
    }
    setBusyKey(null);
  }

  const normalizedFilter = filter.trim().toLowerCase();
  const visibleTeams = normalizedFilter
    ? teams.filter((team) => team.teamName.toLowerCase().includes(normalizedFilter))
    : teams;

  return (
    <div className="space-y-3">
      <div className="grid grid-cols-1 gap-2 rounded-lg border border-border bg-card p-3.5 sm:grid-cols-3">
        <Select value={scope} onValueChange={(value) => value && setScope(value)}>
          <SelectTrigger size="compact">
            <SelectValue placeholder={gt`Select competition`} />
          </SelectTrigger>
          <SelectPopup>
            {groups.map((group) => (
              <SelectItem key={group.scope} value={group.scope}>
                {group.title}
              </SelectItem>
            ))}
          </SelectPopup>
        </Select>
        <Input
          size="compact"
          placeholder={gt`Filter team…`}
          value={filter}
          onChange={(event) => setFilter(event.target.value)}
        />
        <Input
          size="compact"
          placeholder={gt`Audit reason (optional)`}
          value={reason}
          onChange={(event) => setReason(event.target.value)}
        />
      </div>

      {error ? <p className="text-xs text-destructive-foreground">{error}</p> : null}
      {notice ? <p className="text-xs text-success-foreground">{notice}</p> : null}

      <div className="divide-y divide-border/70 rounded-lg border border-border bg-card">
        {loading ? (
          <div className="flex justify-center p-8">
            <Spinner />
          </div>
        ) : visibleTeams.length === 0 ? (
          <div className="p-6 text-center text-xs text-muted-foreground">
            <T>No teams matched this filter.</T>
          </div>
        ) : (
          visibleTeams.slice(0, 60).map((team) => {
            const key = achievementTeamKey(team);
            const complete = Boolean(team.complete ?? team.won);
            return (
              <div
                key={key}
                className="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2"
              >
                <div className="min-w-0 flex-1">
                  <div className="flex flex-wrap items-center gap-1.5">
                    <span className="truncate text-xs font-medium text-foreground">
                      {team.teamName}
                    </span>
                    <Badge variant={complete ? "success" : "outline"} size="sm">
                      {complete ? <T>Complete</T> : <T>Incomplete</T>}
                    </Badge>
                    {team.adminOverride ? (
                      <Badge variant="warning" size="sm">
                        <T>Override</T>
                      </Badge>
                    ) : null}
                    {team.points !== undefined ? (
                      <span className="text-2xs text-muted-foreground tabular-nums">
                        {gt`${team.points} pts`}
                      </span>
                    ) : null}
                  </div>
                </div>
                <div className="flex shrink-0 items-center gap-1">
                  {!complete ? (
                    <Button
                      size="xs"
                      variant="outline"
                      disabled={busyKey !== null}
                      onClick={() => void runOperation(team, "grant")}
                    >
                      <T>Grant</T>
                    </Button>
                  ) : (
                    <Button
                      size="xs"
                      variant="ghost-muted"
                      disabled={busyKey !== null}
                      onClick={() => void runOperation(team, "revoke")}
                    >
                      <T>Revoke</T>
                    </Button>
                  )}
                  {team.adminOverride ? (
                    <Button
                      size="xs"
                      variant="ghost-muted"
                      disabled={busyKey !== null}
                      onClick={() => void runOperation(team, "restore")}
                    >
                      <T>Restore</T>
                    </Button>
                  ) : null}
                </div>
              </div>
            );
          })
        )}
      </div>
    </div>
  );
}

interface PredictorFetchState {
  readonly key: string;
  readonly data: PredictorStateResponse | null;
  readonly error: string | null;
}

function PlayerPredictorSection({
  account,
  onMutated,
}: {
  readonly account: AdminAccountDetail;
  readonly onMutated: () => void;
}) {
  const gt = useGT();
  const [season, setSeason] = useState<number | undefined>(undefined);
  const [round, setRound] = useState<number | undefined>(undefined);
  const [refreshTick, setRefreshTick] = useState(1);
  const [fetchState, setFetchState] = useState<PredictorFetchState>({
    key: "",
    data: null,
    error: null,
  });
  const [actionError, setActionError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);

  const [editingFixture, setEditingFixture] = useState<PredictorFixtureItem | null>(null);
  const [homeScore, setHomeScore] = useState("0");
  const [awayScore, setAwayScore] = useState("0");
  const [preview, setPreview] = useState<PredictorPreviewPayload | null>(null);
  const [reason, setReason] = useState("");
  const [busy, setBusy] = useState<"preview" | "save" | null>(null);

  const requestKey = `${account.id}\0${season ?? ""}\0${round ?? ""}\0${refreshTick}`;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- loads Amenyah predictor league fixtures and member predictions
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .getPredictorState(account.id, { season, round }, controller.signal)
      .then((response) => setFetchState({ key: requestKey, data: response, error: null }))
      .catch((cause) => {
        if (!controller.signal.aborted) {
          setFetchState((current) => ({
            ...current,
            key: requestKey,
            error: cause instanceof Error ? cause.message : gt`Could not load predictor state.`,
          }));
        }
      });
    return () => controller.abort();
  }, [account.id, season, round, requestKey, gt]);

  const loading = fetchState.key !== requestKey;
  const state = fetchState.data;
  const error = actionError ?? fetchState.error;

  async function handlePreview() {
    if (!editingFixture || state?.season === undefined || state.round === undefined) return;
    const h = Number.parseInt(homeScore, 10);
    const a = Number.parseInt(awayScore, 10);
    if (!Number.isSafeInteger(h) || h < 0 || h > 9 || !Number.isSafeInteger(a) || a < 0 || a > 9) {
      setActionError(gt`Predicted goals must be whole numbers from 0 to 9.`);
      return;
    }
    setBusy("preview");
    setActionError(null);
    setNotice(null);
    try {
      const response = await teamsAdminClient.previewPrediction(account.id, {
        operation: "preview",
        season: state.season,
        round: state.round,
        fixtureId: editingFixture.id,
        homeScore: h,
        awayScore: a,
      });
      setPreview(response.preview);
    } catch (cause) {
      setActionError(cause instanceof Error ? cause.message : gt`Could not preview correction.`);
    }
    setBusy(null);
  }

  async function handleSave() {
    if (!preview) return;
    setBusy("save");
    setActionError(null);
    setNotice(null);
    try {
      await teamsAdminClient.savePrediction(account.id, {
        operation: "save",
        season: preview.season,
        round: preview.round,
        fixtureId: preview.fixtureId,
        homeScore: preview.after.home,
        awayScore: preview.after.away,
        confirm: true,
        expectedToken: preview.token,
        commandId: newCommandId(),
        reason: reason.trim().length >= 3 ? reason.trim() : "Predictor correction",
      });
      setNotice(
        gt`Saved ${preview.homeTeam} vs ${preview.awayTeam} (${preview.after.home}-${preview.after.away}).`,
      );
      setPreview(null);
      setEditingFixture(null);
      setReason("");
      setRefreshTick((tick) => tick + 1);
      onMutated();
    } catch (cause) {
      setActionError(cause instanceof Error ? cause.message : gt`Could not save correction.`);
    }
    setBusy(null);
  }

  if (loading && !state) {
    return (
      <div className="flex justify-center p-8">
        <Spinner />
      </div>
    );
  }

  if (!state?.member) {
    return (
      <div className="rounded-lg border border-border bg-card p-6 text-center text-xs text-muted-foreground">
        <T>This player is not in the Amenyah predictor league.</T>
      </div>
    );
  }

  return (
    <div className="space-y-3">
      <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-border bg-card p-3.5">
        <div>
          <div className="text-xs font-medium text-foreground">{state.member.league}</div>
          <div className="text-2xs text-muted-foreground tabular-nums">
            {gt`Total points: ${state.member.totalPoints}`}
          </div>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <div className="w-28">
            <Select
              value={String(state.season ?? "")}
              onValueChange={(value) => {
                if (!value) return;
                setSeason(Number(value));
                setRound(undefined);
                setEditingFixture(null);
                setPreview(null);
              }}
            >
              <SelectTrigger size="compact">
                <SelectValue />
              </SelectTrigger>
              <SelectPopup>
                {state.seasons.map((entry) => (
                  <SelectItem key={entry} value={String(entry)}>
                    {String(entry)}
                  </SelectItem>
                ))}
              </SelectPopup>
            </Select>
          </div>
          <div className="w-40">
            <Select
              value={String(state.round ?? "")}
              onValueChange={(value) => {
                if (!value) return;
                setRound(Number(value));
                setEditingFixture(null);
                setPreview(null);
              }}
            >
              <SelectTrigger size="compact">
                <SelectValue />
              </SelectTrigger>
              <SelectPopup>
                {state.rounds.map((entry) => (
                  <SelectItem key={entry.id} value={String(entry.id)}>
                    {entry.title ? gt`GW ${entry.id} · ${entry.title}` : gt`GW ${entry.id}`}
                  </SelectItem>
                ))}
              </SelectPopup>
            </Select>
          </div>
        </div>
      </div>

      {error ? <p className="text-xs text-destructive-foreground">{error}</p> : null}
      {notice ? <p className="text-xs text-success-foreground">{notice}</p> : null}

      {editingFixture ? (
        <div className="space-y-2.5 rounded-lg border border-border bg-card p-3.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-medium text-foreground">
              {editingFixture.homeTeam} vs {editingFixture.awayTeam}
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

          <div className="flex flex-wrap items-center gap-2">
            <div className="w-20">
              <Input
                size="compact"
                type="number"
                font="mono"
                min={0}
                max={9}
                value={homeScore}
                onChange={(event) => {
                  setHomeScore(event.target.value);
                  setPreview(null);
                }}
              />
            </div>
            <span className="text-xs text-muted-foreground">-</span>
            <div className="w-20">
              <Input
                size="compact"
                type="number"
                font="mono"
                min={0}
                max={9}
                value={awayScore}
                onChange={(event) => {
                  setAwayScore(event.target.value);
                  setPreview(null);
                }}
              />
            </div>
            <Button
              size="xs"
              variant="outline"
              disabled={busy !== null}
              onClick={() => void handlePreview()}
            >
              {busy === "preview" ? <Spinner /> : null}
              <span>
                <T>Preview correction</T>
              </span>
            </Button>
          </div>

          {preview ? (
            <div className="space-y-2 rounded-md border border-border/70 bg-muted/40 p-3 text-xs">
              <div className="flex flex-wrap items-center justify-between gap-2 tabular-nums">
                <span>
                  {gt`Prediction: ${preview.before.home}-${preview.before.away} → ${preview.after.home}-${preview.after.away}`}
                </span>
                <span>
                  {gt`League total: ${preview.before.totalPoints} → ${preview.after.totalPoints} pts`}
                </span>
              </div>
              <Input
                size="compact"
                placeholder={gt`Audit reason (optional)`}
                value={reason}
                onChange={(event) => setReason(event.target.value)}
              />
              <div className="flex justify-end">
                <Button size="xs" disabled={busy !== null} onClick={() => void handleSave()}>
                  {busy === "save" ? <Spinner /> : null}
                  <span>
                    <T>Confirm & save</T>
                  </span>
                </Button>
              </div>
            </div>
          ) : null}
        </div>
      ) : null}

      <div className="divide-y divide-border/70 rounded-lg border border-border bg-card">
        {state.fixtures.map((fixture) => {
          const hasPrediction = fixture.home !== null && fixture.away !== null;
          return (
            <div
              key={fixture.id}
              className="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2.5"
            >
              <div className="min-w-0 flex-1">
                <div className="text-xs font-medium text-foreground">
                  {fixture.homeTeam} vs {fixture.awayTeam}
                </div>
                <div className="mt-0.5 flex flex-wrap items-center gap-2 text-2xs text-muted-foreground tabular-nums">
                  <span>
                    {hasPrediction ? gt`Pick ${fixture.home}-${fixture.away}` : gt`No prediction`}
                  </span>
                  {fixture.finished &&
                  fixture.actualHome !== null &&
                  fixture.actualAway !== null ? (
                    <span>{gt`FT ${fixture.actualHome}-${fixture.actualAway}`}</span>
                  ) : null}
                  {fixture.points !== null ? (
                    <Badge variant="secondary" size="sm">
                      {gt`${fixture.points} pts`}
                    </Badge>
                  ) : null}
                </div>
              </div>
              <Button
                size="xs"
                variant="outline"
                disabled={!hasPrediction}
                onClick={() => {
                  setEditingFixture(fixture);
                  setHomeScore(String(fixture.home ?? 0));
                  setAwayScore(String(fixture.away ?? 0));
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
    </div>
  );
}

interface PlayerFeedbackFetchState {
  readonly key: string;
  readonly reports: ReadonlyArray<FeedbackReport>;
  readonly error: string | null;
}

function PlayerFeedbackSection({
  account,
  onOpenFeedback,
}: {
  readonly account: AdminAccountDetail;
  readonly onOpenFeedback?: ((reportId: string) => void) | undefined;
}) {
  const gt = useGT();
  const [refreshTick, setRefreshTick] = useState(1);
  const [fetchState, setFetchState] = useState<PlayerFeedbackFetchState>({
    key: "",
    reports: [],
    error: null,
  });

  const requestKey = `${account.id}\0${account.username}\0${refreshTick}`;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- loads feedback reports submitted by this player
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .listFeedback({ status: "all", q: account.username, page: 1 }, controller.signal)
      .then((response) => {
        const lowerUser = account.username.toLowerCase();
        const mine = response.reports.filter(
          (report) =>
            report.accountId === account.id || report.submitter.toLowerCase() === lowerUser,
        );
        setFetchState({ key: requestKey, reports: mine, error: null });
      })
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setFetchState((current) => ({
          key: requestKey,
          reports: current.reports,
          error: cause instanceof Error ? cause.message : gt`Could not load player feedback.`,
        }));
      });
    return () => controller.abort();
  }, [account.id, account.username, requestKey, gt]);

  const loading = fetchState.key !== requestKey;
  const { reports, error } = fetchState;

  return (
    <div className="space-y-3">
      <div className="flex items-center justify-between gap-2">
        <span className="text-xs text-muted-foreground">
          {gt`${reports.length} feedback report(s) from @${account.username}`}
        </span>
        <Button
          size="icon-xs"
          variant="ghost-muted"
          aria-label={gt`Refresh player feedback`}
          onClick={() => setRefreshTick((tick) => tick + 1)}
          disabled={loading}
        >
          <RefreshCwIcon />
        </Button>
      </div>

      {error ? <p className="text-xs text-destructive-foreground">{error}</p> : null}

      <div className="divide-y divide-border/70 rounded-lg border border-border bg-card">
        {loading && reports.length === 0 ? (
          <div className="flex justify-center p-8">
            <Spinner />
          </div>
        ) : reports.length === 0 ? (
          <div className="p-6 text-center text-xs text-muted-foreground">
            <T>No feedback reports found for this player.</T>
          </div>
        ) : (
          reports.map((report) => (
            <button
              key={report.id}
              type="button"
              onClick={() => onOpenFeedback?.(report.id)}
              className="flex w-full flex-col gap-1 px-3.5 py-2.5 text-left transition-colors hover:bg-accent/45"
            >
              <div className="flex flex-wrap items-center gap-1.5">
                <Badge
                  variant={
                    report.status === "done"
                      ? "success"
                      : report.status === "new"
                        ? "info"
                        : report.status === "in_progress"
                          ? "warning"
                          : "outline"
                  }
                  size="sm"
                >
                  {report.status.replace("_", " ")}
                </Badge>
                <Badge variant="outline" size="sm">
                  {report.category}
                </Badge>
                {report.path ? (
                  <span className="font-mono text-2xs text-muted-foreground">{report.path}</span>
                ) : null}
                <span className="ml-auto text-2xs text-muted-foreground tabular-nums">
                  {formatRelativeTime(report.createdAt)}
                </span>
              </div>
              <p className="line-clamp-2 text-xs text-foreground">{report.message}</p>
            </button>
          ))
        )}
      </div>
    </div>
  );
}
