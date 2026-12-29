import { scopeProjectRef, scopeThreadRef } from "@t3tools/client-runtime/environment";
import { useNavigate } from "@tanstack/react-router";
import { msg, T, useGT, useMessages } from "gt-react";
import {
  ArrowLeftIcon,
  CheckSquareIcon,
  ExternalLinkIcon,
  GiftIcon,
  HistoryIcon,
  ImageIcon,
  MessageSquarePlusIcon,
  MonitorIcon,
  PlusIcon,
  RefreshCwIcon,
  SearchIcon,
  SendIcon,
  SlidersHorizontalIcon,
  SmartphoneIcon,
  SquareIcon,
  UserIcon,
  XIcon,
} from "lucide-react";
import { type FormEvent, useEffect, useEffectEvent, useState } from "react";

import { useComposerDraftStore } from "~/composerDraftStore";
import { useNewThreadHandler } from "~/hooks/useHandleNewThread";
import { randomUUID } from "~/lib/utils";
import { useProjects, useVisibleThreadShells } from "~/state/entities";
import { buildThreadRouteParams } from "~/threadRoutes";
import { Badge } from "~/components/ui/badge";
import { Button } from "~/components/ui/button";
import { Dialog, DialogPopup } from "~/components/ui/dialog";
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
import { Textarea } from "~/components/ui/textarea";
import { toastManager } from "~/components/ui/toast";

import {
  type FeedbackFilterStatus,
  type FeedbackPriority,
  type FeedbackReport,
  type FeedbackResolutionType,
  type FeedbackStatus,
  formatCompactNumber,
  formatRelativeTime,
  formatShortDateTime,
  newCommandId,
  teamsAdminClient,
} from "./teamsAdminClient";
import {
  classifyFeedbackMode,
  DEFAULT_256TEAMS_REPO,
  type FeedbackGameMode,
  find256TeamsProject,
  parseFeedbackTelemetry,
  resolveLaunchModelSelection,
  setTeamsAdminLaunchProvider,
  useTeamsAdminLaunchProvider,
} from "./teamsAdminLaunch";
import { linkFeedbackReportsToThread, toLinkedFeedbackRef } from "./teamsAdminThreadLinks";

interface TeamsAdminFeedbackViewProps {
  readonly compact: boolean;
  readonly initialReportId?: string | null | undefined;
  readonly targetThreadId?: string | null | undefined;
  readonly onClearTargetThread?: () => void;
  readonly onOpenPlayer: (accountId: string) => void;
  readonly onOpenAudit: (targetId: string) => void;
  readonly onMutated: () => void;
}

const STATUS_FILTERS = [
  { value: "open" as const, label: msg("Open") },
  { value: "new" as const, label: msg("New") },
  { value: "in_progress" as const, label: msg("In progress") },
  { value: "on_hold" as const, label: msg("On hold") },
  { value: "done" as const, label: msg("Done") },
  { value: "dismissed" as const, label: msg("Dismissed") },
  { value: "all" as const, label: msg("All") },
] as const;

const CATEGORY_OPTIONS = [
  { value: "all", label: msg("All categories") },
  { value: "bug", label: msg("Bug") },
  { value: "data", label: msg("Data") },
  { value: "feature", label: msg("Feature") },
  { value: "general", label: msg("General") },
  { value: "other", label: msg("Other") },
] as const;

const MODE_LABELS = {
  club_manager: msg("Club Manager"),
  world_cup: msg("World Cup"),
  club_world: msg("Club World"),
  predictor: msg("Predictor"),
  match_2d: msg("2D Match"),
  data: msg("Data"),
} as const;

const LAUNCH_PROVIDER_OPTIONS = [
  { value: "auto" as const, label: msg("Auto") },
  { value: "codex" as const, label: msg("Codex") },
  { value: "antigravity" as const, label: msg("Antigravity") },
] as const;

const STATUS_LABELS = {
  new: msg("New"),
  in_progress: msg("In progress"),
  on_hold: msg("On hold"),
  done: msg("Done"),
  dismissed: msg("Dismissed"),
} as const;

const QUICK_REPLIES = [
  {
    id: "fixed",
    label: msg("Fixed live"),
    resolution: "fixed" as const,
    text: msg(
      "Thanks for reporting. This is fixed in the latest update. Refresh 256teams to grab it.",
    ),
  },
  {
    id: "added",
    label: msg("Added"),
    resolution: "added" as const,
    text: msg("Great suggestion. We added this to 256teams in the latest update."),
  },
  {
    id: "answered",
    label: msg("Answered"),
    resolution: "answered" as const,
    text: msg("Thanks for reaching out. Let us know if you run into anything else."),
  },
  {
    id: "compensated",
    label: msg("Compensated"),
    resolution: "answered" as const,
    text: msg("Thanks for reporting this. We added a reward to your account."),
  },
] as const;

const REWARD_AMOUNT_PRESETS = [100, 500, 1000, 5000] as const;

function statusVariant(status: FeedbackStatus) {
  switch (status) {
    case "new":
      return "info" as const;
    case "in_progress":
      return "warning" as const;
    case "done":
      return "success" as const;
    case "dismissed":
      return "outline" as const;
    default:
      return "secondary" as const;
  }
}

function priorityVariant(priority: FeedbackPriority) {
  switch (priority) {
    case "urgent":
      return "error" as const;
    case "high":
      return "warning" as const;
    case "low":
      return "outline" as const;
    default:
      return "secondary" as const;
  }
}

function defaultResolutionForCategory(category: string): FeedbackResolutionType {
  if (category === "bug") return "fixed";
  if (category === "feature") return "added";
  return "answered";
}

type FixPromptPreset = "fix" | "investigate" | "repro-test" | "data-fix";

function buildFixInThreadPrompt(
  reports: ReadonlyArray<FeedbackReport>,
  preset: FixPromptPreset,
): string {
  const lead =
    preset === "investigate"
      ? reports.length === 1
        ? `Investigate and root-cause this 256teams ${reports[0]!.category} report (explain the exact cause and proposed fix first before editing files):`
        : `Investigate and root-cause these ${reports.length} related 256teams reports (explain the shared root cause and proposed fix before editing files):`
      : preset === "repro-test"
        ? reports.length === 1
          ? `Write a regression test reproducing this 256teams ${reports[0]!.category} report, then implement and verify the fix:`
          : `Write regression test coverage reproducing these ${reports.length} related 256teams reports, then implement and verify the fix:`
        : preset === "data-fix"
          ? reports.length === 1
            ? `Fix this 256teams team/league/ratings data report and verify any related data files or schema checks:`
            : `Fix these ${reports.length} 256teams team/league/ratings data reports and verify related data files:`
          : reports.length === 1
            ? `Investigate and fix this 256teams ${reports[0]!.category} feedback report:`
            : `Investigate and fix these ${reports.length} related 256teams feedback reports:`;

  const mcpHint =
    "Tip: you have the read-only `teams256-admin` MCP tools (`teams256_get_player`, `teams256_get_player_cards`, `teams256_predictor_league`, `teams256_list_feedback`) if you need live player, predictor, or report context.";

  if (reports.length === 1) {
    const report = reports[0]!;
    const lines = [
      lead,
      "",
      `- Report ID: ${report.id}`,
      `- Submitter: ${report.submitter}${report.accountId ? ` (account ${report.accountId})` : ""}`,
      `- Status / Priority: ${report.status} / ${report.priority}`,
      ...(report.path ? [`- Page path: ${report.path}`] : []),
      ...(report.clientBuild ? [`- Client build: ${report.clientBuild}`] : []),
      ...(report.cloudflareVersion ? [`- Cloudflare version: ${report.cloudflareVersion}`] : []),
      "",
      "User report:",
      report.message,
    ];
    if (report.internalNote.trim()) {
      lines.push("", "Internal note:", report.internalNote.trim());
    }
    lines.push("", mcpHint);
    return lines.join("\n");
  }

  const lines = [lead, ""];
  for (const [index, report] of reports.entries()) {
    lines.push(
      `### Report ${index + 1}: ${report.category} (${report.priority}) by ${report.submitter}`,
      `- Report ID: ${report.id}`,
      ...(report.accountId ? [`- Account ID: ${report.accountId}`] : []),
      ...(report.path ? [`- Page path: ${report.path}`] : []),
      ...(report.clientBuild ? [`- Client build: ${report.clientBuild}`] : []),
      report.message,
      ...(report.internalNote.trim() ? [`Internal note: ${report.internalNote.trim()}`] : []),
      "",
    );
  }
  lines.push(mcpHint);
  return lines.join("\n").trim();
}

function extensionForImageMime(mimeType: string): string {
  const clean = mimeType.split(";", 1)[0]?.trim().toLowerCase() ?? "";
  if (clean === "image/jpeg" || clean === "image/jpg") return "jpg";
  if (clean === "image/webp") return "webp";
  if (clean === "image/gif") return "gif";
  return "png";
}

function isEditableElement(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  const tag = target.tagName;
  return (
    tag === "INPUT" ||
    tag === "TEXTAREA" ||
    tag === "SELECT" ||
    target.isContentEditable ||
    target.closest('[contenteditable="true"]') !== null
  );
}

interface ScreenshotState {
  readonly reportId: string;
  readonly url: string | null;
  readonly error: string | null;
}

function FeedbackScreenshotPreview({ reportId }: { readonly reportId: string }) {
  const gt = useGT();
  const [shotState, setShotState] = useState<ScreenshotState>({
    reportId: "",
    url: null,
    error: null,
  });
  const [lightboxOpen, setLightboxOpen] = useState(false);

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- loads authenticated screenshot blob and revokes object URL on cleanup
  useEffect(() => {
    const controller = new AbortController();
    let createdUrl: string | null = null;
    void teamsAdminClient
      .fetchFeedbackScreenshotBlob(reportId, controller.signal)
      .then((blob) => {
        if (controller.signal.aborted) return;
        createdUrl = URL.createObjectURL(blob);
        setShotState({ reportId, url: createdUrl, error: null });
      })
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setShotState({
          reportId,
          url: null,
          error: cause instanceof Error ? cause.message : gt`Could not load screenshot.`,
        });
      });
    return () => {
      controller.abort();
      if (createdUrl) URL.revokeObjectURL(createdUrl);
    };
  }, [reportId, gt]);

  const loading = shotState.reportId !== reportId;
  const objectUrl = loading ? null : shotState.url;
  const error = loading ? null : shotState.error;

  if (loading) {
    return (
      <div className="flex items-center gap-2 rounded-lg border border-border/70 bg-muted/30 px-3 py-4 text-xs text-muted-foreground">
        <Spinner />
        <span>
          <T>Loading screenshot…</T>
        </span>
      </div>
    );
  }

  if (error || !objectUrl) {
    return (
      <div className="rounded-lg border border-border/70 bg-muted/30 px-3 py-2.5 text-xs text-muted-foreground">
        {error ?? gt`Screenshot unavailable.`}
      </div>
    );
  }

  return (
    <>
      <button
        type="button"
        onClick={() => setLightboxOpen(true)}
        className="group relative block overflow-hidden rounded-lg border border-border bg-muted/30 text-left"
      >
        <img
          src={objectUrl}
          alt={gt`Feedback screenshot`}
          className="max-h-60 w-full object-contain transition-opacity group-hover:opacity-90"
        />
        <span className="absolute right-2 bottom-2 rounded-md border border-border bg-background/90 px-2 py-0.5 text-2xs font-medium text-foreground">
          <T>Click to expand</T>
        </span>
      </button>
      <Dialog open={lightboxOpen} onOpenChange={setLightboxOpen}>
        <DialogPopup variant="media">
          <img
            src={objectUrl}
            alt={gt`Feedback screenshot full view`}
            className="max-h-[85vh] max-w-[90vw] rounded-lg object-contain"
          />
        </DialogPopup>
      </Dialog>
    </>
  );
}

interface RewardReporterDrawerProps {
  readonly accountId: string;
  readonly submitter: string;
  readonly reportId: string;
  readonly onRewarded: (summary: string) => void;
  readonly onClose: () => void;
}

function RewardReporterDrawer(props: RewardReporterDrawerProps) {
  const gt = useGT();
  const [kind, setKind] = useState<"coins" | "gems" | "supporter30">("gems");
  const [amountInput, setAmountInput] = useState("500");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  async function handleSendReward(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setBusy(true);
    setError(null);
    try {
      const { account } = await teamsAdminClient.getAccount(props.accountId);
      const reason = `Feedback reward for report ${props.reportId}`;
      if (kind === "supporter30") {
        await teamsAdminClient.adjustMembership(props.accountId, {
          operation: "grant",
          plan: "plus",
          duration: "30",
          expectedVersion: account.membershipGrant?.version ?? 0,
          commandId: newCommandId(),
          reason,
        });
        props.onRewarded(gt`Granted 30 days of 256 Supporter to ${props.submitter}.`);
      } else {
        const delta = Number.parseInt(amountInput.trim(), 10);
        if (!Number.isSafeInteger(delta) || delta <= 0) {
          setError(gt`Enter a positive whole number.`);
          setBusy(false);
          return;
        }
        await teamsAdminClient.adjustBalance(props.accountId, {
          currency: kind,
          delta,
          expectedBalance: kind === "gems" ? account.gems : account.coins,
          expectedVersion: kind === "gems" ? account.gemVersion : null,
          commandId: newCommandId(),
          reason,
        });
        props.onRewarded(gt`Added +${formatCompactNumber(delta)} ${kind} to ${props.submitter}.`);
      }
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : gt`Could not send reward.`);
    }
    setBusy(false);
  }

  return (
    <form
      onSubmit={(event) => void handleSendReward(event)}
      className="space-y-2.5 rounded-lg border border-border bg-card p-3.5"
    >
      <div className="flex items-center justify-between gap-2">
        <div className="flex items-center gap-1.5 text-xs font-medium text-foreground">
          <GiftIcon className="size-3.5 text-muted-foreground" />
          <span>{gt`Reward ${props.submitter}`}</span>
        </div>
        <Button size="xs" variant="ghost-muted" onClick={props.onClose}>
          <T>Close</T>
        </Button>
      </div>

      <div className="flex flex-wrap items-center gap-1.5">
        <Button
          size="xs"
          variant={kind === "gems" ? "secondary" : "ghost-muted"}
          onClick={() => setKind("gems")}
        >
          <T>Gems</T>
        </Button>
        <Button
          size="xs"
          variant={kind === "coins" ? "secondary" : "ghost-muted"}
          onClick={() => setKind("coins")}
        >
          <T>Coins</T>
        </Button>
        <Button
          size="xs"
          variant={kind === "supporter30" ? "secondary" : "ghost-muted"}
          onClick={() => setKind("supporter30")}
        >
          <T>256 Supporter (30d)</T>
        </Button>
      </div>

      {kind !== "supporter30" ? (
        <div className="flex flex-wrap items-center gap-1.5">
          <div className="w-28">
            <Input
              size="compact"
              font="mono"
              type="number"
              min={1}
              value={amountInput}
              onChange={(event) => setAmountInput(event.target.value)}
              disabled={busy}
            />
          </div>
          {REWARD_AMOUNT_PRESETS.map((preset) => (
            <Button
              key={preset}
              size="xs"
              variant="outline"
              disabled={busy}
              onClick={() => setAmountInput(String(preset))}
            >
              +{formatCompactNumber(preset)}
            </Button>
          ))}
        </div>
      ) : null}

      {error ? <p className="text-xs text-destructive-foreground">{error}</p> : null}

      <div className="flex justify-end">
        <Button type="submit" size="xs" variant="default" disabled={busy}>
          {busy ? <Spinner /> : <GiftIcon />}
          <span>
            <T>Send reward</T>
          </span>
        </Button>
      </div>
    </form>
  );
}

interface FeedbackListFetchState {
  readonly key: string;
  readonly reports: ReadonlyArray<FeedbackReport>;
  readonly total: number;
  readonly hasMore: boolean;
  readonly error: string | null;
}

interface FeedbackDetailFetchState {
  readonly key: string;
  readonly report: FeedbackReport | null;
  readonly error: string | null;
}

export function TeamsAdminFeedbackView(props: TeamsAdminFeedbackViewProps) {
  const gt = useGT();
  const messages = useMessages();
  const navigate = useNavigate();
  const projects = useProjects();
  const visibleThreads = useVisibleThreadShells();
  const handleNewThread = useNewThreadHandler();
  const launchProvider = useTeamsAdminLaunchProvider();

  const [statusFilter, setStatusFilter] = useState<FeedbackFilterStatus>("open");
  const [categoryFilter, setCategoryFilter] = useState<string>("all");
  const [searchInput, setSearchInput] = useState("");
  const [appliedSearch, setAppliedSearch] = useState("");
  const [page, setPage] = useState(1);
  const [refreshTick, setRefreshTick] = useState(1);

  const [listState, setListState] = useState<FeedbackListFetchState>({
    key: "",
    reports: [],
    total: 0,
    hasMore: false,
    error: null,
  });

  const [selectedId, setSelectedId] = useState<string | null>(props.initialReportId ?? null);
  const [consumedInitialId, setConsumedInitialId] = useState<string | null>(
    props.initialReportId ?? null,
  );
  if (props.initialReportId && props.initialReportId !== consumedInitialId) {
    setConsumedInitialId(props.initialReportId);
    setSelectedId(props.initialReportId);
  }

  const [selectedById, setSelectedById] = useState<Readonly<Record<string, FeedbackReport>>>({});
  const [lastCheckedId, setLastCheckedId] = useState<string | null>(null);
  const [onlyScreenshot, setOnlyScreenshot] = useState(false);
  const [onlyNotifiable, setOnlyNotifiable] = useState(false);
  const [buildFilter, setBuildFilter] = useState<"all" | "latest" | "older">("all");
  const [deviceFilter, setDeviceFilter] = useState<"all" | "mobile" | "desktop">("all");
  const [modeFilter, setModeFilter] = useState<FeedbackGameMode | null>(null);
  const [pathFilter, setPathFilter] = useState<string | null>(null);
  const [bulkBusy, setBulkBusy] = useState(false);
  const [bulkNotice, setBulkNotice] = useState<string | null>(null);
  const [bulkReplyOpen, setBulkReplyOpen] = useState(false);
  const [bulkResolution, setBulkResolution] = useState<FeedbackResolutionType>("fixed");
  const [bulkNotify, setBulkNotify] = useState(true);
  const [bulkReplyText, setBulkReplyText] = useState(
    () => "Thanks for reporting. This is fixed in the latest update. Refresh 256teams to grab it.",
  );
  const [launchingThread, setLaunchingThread] = useState(false);
  const [rewardDrawerOpen, setRewardDrawerOpen] = useState(false);
  const [compactFiltersOpen, setCompactFiltersOpen] = useState(false);
  const [wideRailOpen, setWideRailOpen] = useState(true);

  const [detailState, setDetailState] = useState<FeedbackDetailFetchState>({
    key: "",
    report: null,
    error: null,
  });

  const [editStatus, setEditStatus] = useState<FeedbackStatus>("new");
  const [editPriority, setEditPriority] = useState<FeedbackPriority>("normal");
  const [editInternalNote, setEditInternalNote] = useState("");
  const [editNotify, setEditNotify] = useState(true);
  const [editResolution, setEditResolution] = useState<FeedbackResolutionType>("fixed");
  const [editMessage, setEditMessage] = useState("");
  const [editReason, setEditReason] = useState("");
  const [saving, setSaving] = useState(false);
  const [saveNotice, setSaveNotice] = useState<string | null>(null);
  const [saveError, setSaveError] = useState<string | null>(null);

  function hydrateEditor(report: FeedbackReport) {
    setEditStatus(report.status);
    setEditPriority(report.priority);
    setEditInternalNote(report.internalNote);
    setEditNotify(report.canNotify);
    setEditResolution(report.resolutionType ?? defaultResolutionForCategory(report.category));
    setEditMessage(report.adminMessage ?? "");
    setEditReason("");
    setSaveNotice(null);
    setSaveError(null);
  }

  const listKey = `${statusFilter}\0${categoryFilter}\0${appliedSearch}\0${page}\0${refreshTick}`;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- fetches filtered feedback inbox page when filters change
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .listFeedback(
        {
          status: statusFilter,
          category: categoryFilter === "all" ? undefined : categoryFilter,
          q: appliedSearch || undefined,
          page,
        },
        controller.signal,
      )
      .then((response) => {
        setListState({
          key: listKey,
          reports: response.reports,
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
          error: cause instanceof Error ? cause.message : gt`Could not load feedback inbox.`,
        }));
      });
    return () => controller.abort();
  }, [statusFilter, categoryFilter, appliedSearch, page, listKey, gt]);

  const listLoading = listState.key !== listKey;
  const { reports, total, hasMore, error: listError } = listState;

  // Determine the newest build/deploy version seen in this inbox so older cached reports stand out.
  let newestBuildTimestamp = 0;
  let latestClientBuild: string | null = null;
  let latestCloudflareVersion: string | null = null;
  for (const report of reports) {
    if (
      report.createdAt >= newestBuildTimestamp &&
      (report.clientBuild || report.cloudflareVersion)
    ) {
      newestBuildTimestamp = report.createdAt;
      if (report.clientBuild) latestClientBuild = report.clientBuild;
      if (report.cloudflareVersion) latestCloudflareVersion = report.cloudflareVersion;
    }
  }

  function isOlderBuildReport(report: FeedbackReport): boolean {
    return (
      (latestCloudflareVersion !== null &&
        report.cloudflareVersion !== null &&
        report.cloudflareVersion !== latestCloudflareVersion) ||
      (latestClientBuild !== null &&
        report.clientBuild !== null &&
        report.clientBuild !== latestClientBuild)
    );
  }

  const routeCounts = new Map<string, number>();
  const modeCounts = new Map<FeedbackGameMode, number>();
  for (const report of reports) {
    const cleanPath = report.path?.trim();
    if (cleanPath) {
      routeCounts.set(cleanPath, (routeCounts.get(cleanPath) ?? 0) + 1);
    }
    const mode = classifyFeedbackMode(report);
    if (mode) {
      modeCounts.set(mode, (modeCounts.get(mode) ?? 0) + 1);
    }
  }
  const routeHotspots = [...routeCounts.entries()]
    .toSorted((left, right) => right[1] - left[1] || left[0].localeCompare(right[0]))
    .slice(0, 6);
  const modeBuckets = [...modeCounts.entries()].toSorted((left, right) => right[1] - left[1]);

  const filteredReports = reports.filter((report) => {
    if (onlyScreenshot && !report.hasScreenshot) return false;
    if (onlyNotifiable && !report.canNotify) return false;
    if (pathFilter && (report.path?.trim() ?? "") !== pathFilter) return false;
    if (modeFilter && classifyFeedbackMode(report) !== modeFilter) return false;
    if (deviceFilter !== "all") {
      const telemetry = parseFeedbackTelemetry(report.message);
      if (telemetry.deviceKind !== deviceFilter) return false;
    }
    if (buildFilter === "older" && !isOlderBuildReport(report)) return false;
    if (buildFilter === "latest") {
      if (isOlderBuildReport(report)) return false;
      if (!report.cloudflareVersion && !report.clientBuild) return false;
    }
    return true;
  });

  const matching256Project = find256TeamsProject(projects);
  const openTargetThreads = visibleThreads
    .filter((thread) => thread.settledAt === null)
    .toSorted((left, right) => {
      const leftMatch =
        matching256Project !== null && left.projectId === matching256Project.id ? 0 : 1;
      const rightMatch =
        matching256Project !== null && right.projectId === matching256Project.id ? 0 : 1;
      if (leftMatch !== rightMatch) return leftMatch - rightMatch;
      return right.updatedAt.localeCompare(left.updatedAt);
    })
    .slice(0, 12);

  const activeSelectedId = selectedId ?? (!props.compact ? (filteredReports[0]?.id ?? null) : null);
  const detailKey = activeSelectedId ? `${activeSelectedId}\0${refreshTick}` : null;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- fetches selected report detail and refreshes editor fields
  useEffect(() => {
    if (!activeSelectedId || !detailKey) return;
    const controller = new AbortController();
    void teamsAdminClient
      .getFeedback(activeSelectedId, controller.signal)
      .then(({ report }) => {
        setDetailState({ key: detailKey, report, error: null });
        setEditStatus(report.status);
        setEditPriority(report.priority);
        setEditInternalNote(report.internalNote);
        setEditNotify(report.canNotify);
        setEditResolution(report.resolutionType ?? defaultResolutionForCategory(report.category));
        setEditMessage(report.adminMessage ?? "");
        setEditReason("");
        setSaveNotice(null);
        setSaveError(null);
        setRewardDrawerOpen(false);
      })
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setDetailState((current) => ({
          key: detailKey,
          report: current.report?.id === activeSelectedId ? current.report : null,
          error: cause instanceof Error ? cause.message : gt`Could not load feedback report.`,
        }));
      });
    return () => controller.abort();
  }, [activeSelectedId, detailKey, gt]);

  const detailLoading = detailKey !== null && detailState.key !== detailKey;
  const selectedReport =
    activeSelectedId && detailState.report?.id === activeSelectedId ? detailState.report : null;
  const detailError = activeSelectedId && detailState.key === detailKey ? detailState.error : null;

  async function handleFixInThread(
    targets: ReadonlyArray<FeedbackReport>,
    preset: FixPromptPreset = "fix",
  ) {
    if (targets.length === 0) return;
    const prompt = buildFixInThreadPrompt(targets, preset);
    const matchingProject = find256TeamsProject(projects);

    if (!matchingProject) {
      const params = new URLSearchParams({ prompt, repo: DEFAULT_256TEAMS_REPO });
      void navigate({ href: `/new?${params.toString()}` });
      return;
    }

    setLaunchingThread(true);
    let attachedCount = 0;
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
    linkFeedbackReportsToThread(opened.threadId, targets.map(toLinkedFeedbackRef));

    const screenshotTargets = targets.filter((item) => item.hasScreenshot).slice(0, 6);
    for (const report of screenshotTargets) {
      try {
        const blob = await teamsAdminClient.fetchFeedbackScreenshotBlob(report.id);
        const mimeType = blob.type || "image/png";
        const ext = extensionForImageMime(mimeType);
        const fileName = `feedback-${report.id.slice(0, 8)}.${ext}`;
        const file = new File([blob], fileName, { type: mimeType });
        const previewUrl = URL.createObjectURL(file);
        const added = draftStore.addImage(opened.draftId, {
          type: "image",
          id: randomUUID(),
          name: fileName,
          mimeType,
          sizeBytes: file.size,
          previewUrl,
          file,
        });
        if (added) attachedCount += 1;
      } catch {
        // Ignore individual screenshot fetch failures so the thread still opens cleanly.
      }
    }

    setLaunchingThread(false);
    toastManager.add({
      type: "info",
      title:
        targets.length === 1
          ? gt`Feedback draft ready`
          : gt`${targets.length} reports linked to draft`,
      description:
        attachedCount > 0
          ? gt`Linked thread ready with ${attachedCount} screenshot(s) attached.`
          : gt`Linked to your 256teams thread. Mark fixed from the banner once shipped.`,
    });
  }

  async function handleSendToOpenThread(targets: ReadonlyArray<FeedbackReport>, threadKey: string) {
    if (targets.length === 0) return;
    const thread = openTargetThreads.find(
      (item) => `${item.environmentId}::${item.id}` === threadKey,
    );
    if (!thread) return;

    setLaunchingThread(true);
    const threadRef = scopeThreadRef(thread.environmentId, thread.id);
    const draftStore = useComposerDraftStore.getState();
    const existingPrompt = draftStore.getComposerDraft(threadRef)?.prompt?.trim() ?? "";
    const addition = buildFixInThreadPrompt(targets, "fix");
    const nextPrompt = existingPrompt ? `${existingPrompt}\n\n---\n\n${addition}` : addition;
    draftStore.setPrompt(threadRef, nextPrompt);
    linkFeedbackReportsToThread(thread.id, targets.map(toLinkedFeedbackRef));

    let attachedCount = 0;
    const screenshotTargets = targets.filter((item) => item.hasScreenshot).slice(0, 6);
    for (const report of screenshotTargets) {
      try {
        const blob = await teamsAdminClient.fetchFeedbackScreenshotBlob(report.id);
        const mimeType = blob.type || "image/png";
        const ext = extensionForImageMime(mimeType);
        const fileName = `feedback-${report.id.slice(0, 8)}.${ext}`;
        const file = new File([blob], fileName, { type: mimeType });
        const previewUrl = URL.createObjectURL(file);
        const added = draftStore.addImage(threadRef, {
          type: "image",
          id: randomUUID(),
          name: fileName,
          mimeType,
          sizeBytes: file.size,
          previewUrl,
          file,
        });
        if (added) attachedCount += 1;
      } catch {
        // Ignore individual screenshot failures.
      }
    }

    setLaunchingThread(false);
    toastManager.add({
      type: "info",
      title: gt`Appended to "${thread.title}"`,
      description:
        attachedCount > 0
          ? gt`Added ${targets.length} report(s) and ${attachedCount} screenshot(s) to composer.`
          : gt`Added ${targets.length} report(s) and linked to the thread banner.`,
    });
    void navigate({
      to: "/$environmentId/$threadId",
      params: buildThreadRouteParams(threadRef),
    });
  }

  const onKeyDown = useEffectEvent((event: KeyboardEvent) => {
    if (event.metaKey || event.ctrlKey || event.altKey) return;
    if (isEditableElement(event.target)) return;
    if (filteredReports.length === 0) return;
    const key = event.key.toLowerCase();
    if (key === "j" || key === "k") {
      event.preventDefault();
      const index = filteredReports.findIndex((item) => item.id === activeSelectedId);
      const nextIndex =
        key === "j"
          ? index < 0
            ? 0
            : Math.min(filteredReports.length - 1, index + 1)
          : index <= 0
            ? 0
            : index - 1;
      const target = filteredReports[nextIndex];
      if (target) setSelectedId(target.id);
    } else if (key === "f" && selectedReport && !launchingThread) {
      event.preventDefault();
      void handleFixInThread([selectedReport]);
    } else if (key === "x" && selectedReport) {
      event.preventDefault();
      toggleChecked(selectedReport, false);
    }
  });

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- binds J/K/F keyboard triage shortcuts while inbox is mounted
  useEffect(() => {
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, []);

  function handleSearchSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setPage(1);
    setAppliedSearch(searchInput.trim());
  }

  function toggleChecked(report: FeedbackReport, shiftKey: boolean) {
    if (shiftKey && lastCheckedId) {
      const anchorIndex = filteredReports.findIndex((item) => item.id === lastCheckedId);
      const currentIndex = filteredReports.findIndex((item) => item.id === report.id);
      if (anchorIndex >= 0 && currentIndex >= 0) {
        const start = Math.min(anchorIndex, currentIndex);
        const end = Math.max(anchorIndex, currentIndex);
        const slice = filteredReports.slice(start, end + 1);
        setSelectedById((current) => {
          const next = { ...current };
          for (const item of slice) {
            next[item.id] = item;
          }
          return next;
        });
        setLastCheckedId(report.id);
        return;
      }
    }
    setSelectedById((current) => {
      if (current[report.id]) {
        const next = { ...current };
        delete next[report.id];
        return next;
      }
      return { ...current, [report.id]: report };
    });
    setLastCheckedId(report.id);
  }

  function clearSelectedBatch() {
    setSelectedById({});
    setLastCheckedId(null);
    setBulkReplyOpen(false);
  }

  function selectAllOnPage() {
    setSelectedById((current) => {
      const next = { ...current };
      for (const report of filteredReports) {
        next[report.id] = report;
      }
      return next;
    });
  }

  function unselectAllOnPage() {
    setSelectedById((current) => {
      const next = { ...current };
      for (const report of filteredReports) {
        delete next[report.id];
      }
      return next;
    });
  }

  const selectedBatchReports = Object.values(selectedById);

  async function handleBulkStatus(targetStatus: "in_progress" | "done" | "dismissed") {
    const targets = selectedBatchReports;
    if (targets.length === 0) return;
    setBulkBusy(true);
    setBulkNotice(null);
    let updatedCount = 0;
    let failedCount = 0;
    for (const report of targets) {
      try {
        const latest = await teamsAdminClient
          .getFeedback(report.id)
          .then((res) => res.report)
          .catch(() => report);
        await teamsAdminClient.updateFeedback(latest.id, {
          status: targetStatus,
          priority: latest.priority,
          internalNote: latest.internalNote,
          notify: false,
          version: latest.version,
          commandId: newCommandId(),
          reason: `Bulk feedback update to ${targetStatus}`,
        });
        updatedCount += 1;
      } catch {
        failedCount += 1;
      }
    }
    setBulkBusy(false);
    clearSelectedBatch();
    setBulkNotice(
      failedCount > 0
        ? gt`Updated ${updatedCount} reports (${failedCount} skipped or conflicted).`
        : gt`Updated ${updatedCount} reports to ${targetStatus.replace("_", " ")}.`,
    );
    props.onMutated();
    setRefreshTick((tick) => tick + 1);
  }

  async function handleBulkReplyResolve(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const targets = selectedBatchReports;
    if (targets.length === 0) return;
    const hasAnyNotifiable = targets.some((report) => report.canNotify);
    if (bulkNotify && hasAnyNotifiable && bulkReplyText.trim().length < 3) {
      setBulkNotice(gt`Write a reply of at least 3 characters (or turn off notify).`);
      return;
    }
    setBulkBusy(true);
    setBulkNotice(null);
    let updatedCount = 0;
    let notifiedCount = 0;
    let failedCount = 0;
    for (const report of targets) {
      try {
        const latest = await teamsAdminClient
          .getFeedback(report.id)
          .then((res) => res.report)
          .catch(() => report);
        const notifyThis = bulkNotify && latest.canNotify;
        await teamsAdminClient.updateFeedback(latest.id, {
          status: "done",
          priority: latest.priority,
          internalNote: latest.internalNote,
          notify: notifyThis,
          ...(notifyThis ? { resolutionType: bulkResolution, message: bulkReplyText.trim() } : {}),
          version: latest.version,
          commandId: newCommandId(),
          reason: notifyThis
            ? `Bulk resolved (${bulkResolution}) with player reply`
            : "Bulk resolved without notification",
        });
        updatedCount += 1;
        if (notifyThis) notifiedCount += 1;
      } catch {
        failedCount += 1;
      }
    }
    setBulkBusy(false);
    clearSelectedBatch();
    setBulkNotice(
      failedCount > 0
        ? gt`Resolved ${updatedCount} (${notifiedCount} notified, ${failedCount} failed).`
        : notifiedCount > 0
          ? gt`Resolved ${updatedCount} reports and notified ${notifiedCount} player(s).`
          : gt`Resolved ${updatedCount} reports.`,
    );
    props.onMutated();
    setRefreshTick((tick) => tick + 1);
  }

  async function handleSaveReport(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!selectedReport) return;
    const notifyPlayer = editStatus === "done" && editNotify && selectedReport.canNotify;
    if (notifyPlayer && editMessage.trim().length < 3) {
      setSaveError(gt`Write a reply message of at least 3 characters (or turn off notification).`);
      return;
    }
    const auditReason =
      editReason.trim().length >= 3
        ? editReason.trim()
        : `Updated feedback status to ${editStatus} (${editPriority})`;
    setSaving(true);
    setSaveError(null);
    setSaveNotice(null);
    try {
      const { report } = await teamsAdminClient.updateFeedback(selectedReport.id, {
        status: editStatus,
        priority: editPriority,
        internalNote: editInternalNote.trim(),
        notify: notifyPlayer,
        ...(notifyPlayer ? { resolutionType: editResolution, message: editMessage.trim() } : {}),
        version: selectedReport.version,
        commandId: newCommandId(),
        reason: auditReason,
      });
      setDetailState({ key: detailKey ?? "", report, error: null });
      hydrateEditor(report);
      setListState((current) => ({
        ...current,
        reports: current.reports.map((item) => (item.id === report.id ? report : item)),
      }));
      setSaveNotice(
        notifyPlayer
          ? gt`Saved and queued reply notification for ${report.submitter}.`
          : gt`Feedback report updated (v${report.version}).`,
      );
      props.onMutated();
      setRefreshTick((tick) => tick + 1);
    } catch (cause) {
      setSaveError(cause instanceof Error ? cause.message : gt`Could not save feedback changes.`);
    }
    setSaving(false);
  }

  const selectedBatchCount = selectedBatchReports.length;
  const selectedNotifiableCount = selectedBatchReports.filter((report) => report.canNotify).length;
  const visibleCheckedCount = filteredReports.filter((report) =>
    Boolean(selectedById[report.id]),
  ).length;
  const allVisibleChecked =
    filteredReports.length > 0 && visibleCheckedCount === filteredReports.length;
  const pinnedTargetThread = props.targetThreadId
    ? (openTargetThreads.find((thread) => thread.id === props.targetThreadId) ?? null)
    : null;
  const hasQuickFilter =
    onlyScreenshot ||
    onlyNotifiable ||
    buildFilter !== "all" ||
    deviceFilter !== "all" ||
    modeFilter !== null ||
    pathFilter !== null;
  const activeFilterCount =
    (onlyScreenshot ? 1 : 0) +
    (onlyNotifiable ? 1 : 0) +
    (buildFilter !== "all" ? 1 : 0) +
    (deviceFilter !== "all" ? 1 : 0) +
    (modeFilter !== null ? 1 : 0) +
    (pathFilter !== null ? 1 : 0);
  const showDetailOnly = props.compact && selectedId !== null;
  const showListOnly = props.compact && selectedId === null;

  const isSelectedOlderBuild = selectedReport !== null && isOlderBuildReport(selectedReport);

  const filterControlsBody = (
    <div className="space-y-2.5">
      <div className="space-y-1">
        <div className="text-3xs font-medium uppercase tracking-wider text-muted-foreground">
          <T>Status</T>
        </div>
        <div className="flex flex-wrap items-center gap-1">
          {STATUS_FILTERS.map((filter) => (
            <Button
              key={filter.value}
              size="xs"
              variant={statusFilter === filter.value ? "secondary" : "ghost-muted"}
              onClick={() => {
                setStatusFilter(filter.value);
                setPage(1);
              }}
            >
              {messages(filter.label)}
            </Button>
          ))}
        </div>
      </div>

      <form onSubmit={handleSearchSubmit} className="space-y-1.5">
        <div className="flex items-center gap-1.5">
          <div className="min-w-0 flex-1">
            <Input
              size="compact"
              placeholder={gt`Search message or player…`}
              value={searchInput}
              onChange={(event) => setSearchInput(event.target.value)}
            />
          </div>
          <Button type="submit" size="icon-xs" variant="outline" aria-label={gt`Search`}>
            <SearchIcon />
          </Button>
        </div>
        <Select
          value={categoryFilter}
          onValueChange={(value) => {
            setCategoryFilter(value ?? "all");
            setPage(1);
          }}
        >
          <SelectTrigger size="compact">
            <SelectValue />
          </SelectTrigger>
          <SelectPopup>
            {CATEGORY_OPTIONS.map((option) => (
              <SelectItem key={option.value} value={option.value}>
                {messages(option.label)}
              </SelectItem>
            ))}
          </SelectPopup>
        </Select>
      </form>

      <div className="space-y-1">
        <div className="flex items-center justify-between gap-1">
          <span className="text-3xs font-medium uppercase tracking-wider text-muted-foreground">
            <T>Quick filters</T>
          </span>
          {hasQuickFilter ? (
            <Button
              size="xs"
              variant="ghost-muted"
              onClick={() => {
                setOnlyScreenshot(false);
                setOnlyNotifiable(false);
                setBuildFilter("all");
                setDeviceFilter("all");
                setModeFilter(null);
                setPathFilter(null);
              }}
            >
              <T>Reset</T>
            </Button>
          ) : null}
        </div>
        <div className="flex flex-wrap items-center gap-1">
          <Button
            size="xs"
            variant={onlyScreenshot ? "secondary" : "ghost-muted"}
            onClick={() => setOnlyScreenshot((value) => !value)}
          >
            <ImageIcon />
            <span>
              <T>Screenshot</T>
            </span>
          </Button>
          <Button
            size="xs"
            variant={buildFilter === "latest" ? "secondary" : "ghost-muted"}
            onClick={() => setBuildFilter((value) => (value === "latest" ? "all" : "latest"))}
          >
            <T>Latest build</T>
          </Button>
          <Button
            size="xs"
            variant={buildFilter === "older" ? "secondary" : "ghost-muted"}
            onClick={() => setBuildFilter((value) => (value === "older" ? "all" : "older"))}
          >
            <T>Older build</T>
          </Button>
          <Button
            size="xs"
            variant={onlyNotifiable ? "secondary" : "ghost-muted"}
            onClick={() => setOnlyNotifiable((value) => !value)}
          >
            <T>Can notify</T>
          </Button>
          <Button
            size="xs"
            variant={deviceFilter === "mobile" ? "secondary" : "ghost-muted"}
            onClick={() => setDeviceFilter((value) => (value === "mobile" ? "all" : "mobile"))}
          >
            <SmartphoneIcon />
            <span>
              <T>Mobile</T>
            </span>
          </Button>
          <Button
            size="xs"
            variant={deviceFilter === "desktop" ? "secondary" : "ghost-muted"}
            onClick={() => setDeviceFilter((value) => (value === "desktop" ? "all" : "desktop"))}
          >
            <MonitorIcon />
            <span>
              <T>Desktop</T>
            </span>
          </Button>
        </div>
      </div>

      <div className="space-y-1">
        <span className="text-3xs font-medium uppercase tracking-wider text-muted-foreground">
          <T>Launch model</T>
        </span>
        <div className="flex flex-wrap items-center gap-1">
          {LAUNCH_PROVIDER_OPTIONS.map((option) => (
            <Button
              key={option.value}
              size="xs"
              variant={launchProvider === option.value ? "secondary" : "ghost-muted"}
              onClick={() => setTeamsAdminLaunchProvider(option.value)}
            >
              {messages(option.label)}
            </Button>
          ))}
        </div>
      </div>

      {modeBuckets.length > 0 ? (
        <div className="space-y-1">
          <span className="text-3xs font-medium uppercase tracking-wider text-muted-foreground">
            <T>Mode sweep</T>
          </span>
          <div className="flex flex-wrap items-center gap-1">
            {modeBuckets.map(([mode, count]) => {
              const active = modeFilter === mode;
              return (
                <Button
                  key={mode}
                  size="xs"
                  variant={active ? "secondary" : "ghost-muted"}
                  onClick={() => setModeFilter(active ? null : mode)}
                >
                  <span>{messages(MODE_LABELS[mode])}</span>
                  <Badge variant={active ? "info" : "outline"} size="sm">
                    {count}
                  </Badge>
                </Button>
              );
            })}
            {modeFilter && filteredReports.length > 0 ? (
              <Button
                size="xs"
                variant="outline"
                disabled={launchingThread}
                onClick={() =>
                  void handleFixInThread(
                    filteredReports,
                    modeFilter === "data" ? "data-fix" : "fix",
                  )
                }
              >
                <MessageSquarePlusIcon />
                <span>{gt`Sweep ${filteredReports.length}`}</span>
              </Button>
            ) : null}
          </div>
        </div>
      ) : null}

      {routeHotspots.length > 0 ? (
        <div className="space-y-1">
          <span className="text-3xs font-medium uppercase tracking-wider text-muted-foreground">
            <T>Hotspots</T>
          </span>
          <div className="flex flex-wrap items-center gap-1">
            {routeHotspots.map(([routePath, count]) => {
              const active = pathFilter === routePath;
              return (
                <Button
                  key={routePath}
                  size="xs"
                  variant={active ? "secondary" : "ghost-muted"}
                  onClick={() => setPathFilter(active ? null : routePath)}
                >
                  <span className="max-w-32 truncate font-mono text-2xs">{routePath}</span>
                  <Badge variant={active ? "info" : "outline"} size="sm">
                    {count}
                  </Badge>
                </Button>
              );
            })}
            {pathFilter && filteredReports.length > 0 ? (
              <Button
                size="xs"
                variant="outline"
                disabled={launchingThread}
                onClick={() => void handleFixInThread(filteredReports, "fix")}
              >
                <MessageSquarePlusIcon />
                <span>{gt`Fix ${filteredReports.length} on route`}</span>
              </Button>
            ) : null}
          </div>
        </div>
      ) : null}
    </div>
  );

  const wideFilterRail =
    !props.compact && wideRailOpen ? (
      <aside className="hidden min-h-0 w-60 shrink-0 flex-col overflow-hidden border-r border-border/70 xl:flex">
        <div className="min-h-0 flex-1 overflow-y-auto overscroll-contain p-2.5">
          {filterControlsBody}
        </div>
      </aside>
    ) : null;

  const listPane = (
    <div
      className={
        props.compact
          ? "flex min-h-0 flex-1 flex-col overflow-hidden"
          : "flex min-h-0 w-88 shrink-0 flex-col overflow-hidden border-r border-border/70 xl:w-96 2xl:w-104"
      }
    >
      <div className="shrink-0 space-y-1.5 border-b border-border/70 px-2.5 py-2">
        {/* Ultra-compact top bar on wide screens (filter rail is on the left); full quick controls on narrower viewports */}
        <div className="flex flex-wrap items-center justify-between gap-1.5">
          <div className="flex flex-wrap items-center gap-1">
            {!props.compact ? (
              <Button
                size="xs"
                variant={wideRailOpen ? "secondary" : "outline"}
                className="hidden xl:inline-flex"
                onClick={() => setWideRailOpen((open) => !open)}
              >
                <SlidersHorizontalIcon />
                <span>
                  <T>Filters</T>
                </span>
                {activeFilterCount > 0 ? (
                  <Badge variant="info" size="sm">
                    {activeFilterCount}
                  </Badge>
                ) : null}
              </Button>
            ) : null}
            <Button
              size="xs"
              variant={compactFiltersOpen || activeFilterCount > 0 ? "secondary" : "outline"}
              className={props.compact ? undefined : "xl:hidden"}
              onClick={() => setCompactFiltersOpen((open) => !open)}
            >
              <SlidersHorizontalIcon />
              <span>
                <T>Filters</T>
              </span>
              {activeFilterCount > 0 ? (
                <Badge variant="info" size="sm">
                  {activeFilterCount}
                </Badge>
              ) : null}
            </Button>
            {filteredReports.length > 0 ? (
              <Button
                size="xs"
                variant="ghost-muted"
                onClick={() => {
                  if (allVisibleChecked) {
                    unselectAllOnPage();
                  } else {
                    selectAllOnPage();
                  }
                }}
              >
                {allVisibleChecked ? <T>Unselect page</T> : <T>Select page</T>}
              </Button>
            ) : null}
            {statusFilter === "in_progress" && filteredReports.length > 0 ? (
              <Button
                size="xs"
                variant="outline"
                onClick={() => {
                  selectAllOnPage();
                  setBulkResolution("fixed");
                  setBulkNotify(true);
                  setBulkReplyOpen(true);
                }}
              >
                <T>Ship & notify all</T>
              </Button>
            ) : null}
          </div>

          <div className="flex items-center gap-1">
            <span className="text-2xs text-muted-foreground tabular-nums">
              {gt`${filteredReports.length} shown`}
            </span>
            <Button
              size="icon-xs"
              variant="ghost-muted"
              aria-label={gt`Refresh feedback`}
              onClick={() => setRefreshTick((tick) => tick + 1)}
              disabled={listLoading}
            >
              <RefreshCwIcon />
            </Button>
          </div>
        </div>

        {/* Quick inline search on narrower screens when filter drawer is collapsed */}
        {!compactFiltersOpen ? (
          <form
            onSubmit={handleSearchSubmit}
            className={
              props.compact ? "flex items-center gap-1.5" : "flex items-center gap-1.5 xl:hidden"
            }
          >
            <div className="min-w-0 flex-1">
              <Input
                size="compact"
                placeholder={gt`Search message or player…`}
                value={searchInput}
                onChange={(event) => setSearchInput(event.target.value)}
              />
            </div>
            <Button type="submit" size="icon-xs" variant="outline" aria-label={gt`Search`}>
              <SearchIcon />
            </Button>
          </form>
        ) : (
          <div
            className={
              props.compact
                ? "max-h-64 overflow-y-auto overscroll-contain border-t border-border/60 pt-2"
                : "max-h-64 overflow-y-auto overscroll-contain border-t border-border/60 pt-2 xl:hidden"
            }
          >
            {filterControlsBody}
          </div>
        )}

        {pinnedTargetThread ? (
          <div className="flex items-center justify-between gap-2 rounded-md border border-primary/40 bg-primary/10 px-2.5 py-1.5 text-2xs">
            <span className="truncate text-foreground">
              {gt`Picking feedback to add to "${pinnedTargetThread.title}"`}
            </span>
            <Button
              size="icon-xs"
              variant="ghost-muted"
              aria-label={gt`Stop targeting thread`}
              onClick={() => props.onClearTargetThread?.()}
            >
              <XIcon />
            </Button>
          </div>
        ) : null}

        {selectedBatchCount > 0 ? (
          <div className="space-y-2 rounded-md border border-border/80 bg-muted/45 p-2">
            <div className="flex flex-wrap items-center justify-between gap-1">
              <div className="flex flex-wrap items-center gap-1">
                <Badge variant="info" size="sm">
                  {gt`${selectedBatchCount} selected`}
                </Badge>
                {selectedNotifiableCount > 0 ? (
                  <span className="text-2xs text-muted-foreground tabular-nums">
                    {gt`${selectedNotifiableCount} can notify`}
                  </span>
                ) : null}
              </div>
              <Button
                size="xs"
                variant="ghost-muted"
                disabled={bulkBusy}
                onClick={clearSelectedBatch}
              >
                <T>Clear</T>
              </Button>
            </div>

            <div className="flex flex-wrap items-center gap-1">
              {pinnedTargetThread ? (
                <Button
                  size="xs"
                  variant="default"
                  disabled={bulkBusy || launchingThread}
                  onClick={() => {
                    const key = `${pinnedTargetThread.environmentId}::${pinnedTargetThread.id}`;
                    const batch = selectedBatchReports;
                    clearSelectedBatch();
                    props.onClearTargetThread?.();
                    void handleSendToOpenThread(batch, key);
                  }}
                >
                  {launchingThread ? <Spinner /> : <MessageSquarePlusIcon />}
                  <span className="max-w-44 truncate">
                    {gt`Add ${selectedBatchCount} to "${pinnedTargetThread.title}"`}
                  </span>
                </Button>
              ) : null}
              <Button
                size="xs"
                variant={pinnedTargetThread ? "outline" : "default"}
                disabled={bulkBusy || launchingThread}
                onClick={() => {
                  const batch = selectedBatchReports;
                  clearSelectedBatch();
                  void handleFixInThread(batch);
                }}
              >
                {launchingThread ? <Spinner /> : <MessageSquarePlusIcon />}
                <span>{gt`Add ${selectedBatchCount} to 1 thread`}</span>
              </Button>
              {openTargetThreads.length > 0 ? (
                <div className="w-40">
                  <Select
                    value=""
                    onValueChange={(value) => {
                      if (!value) return;
                      const batch = selectedBatchReports;
                      clearSelectedBatch();
                      props.onClearTargetThread?.();
                      void handleSendToOpenThread(batch, value);
                    }}
                  >
                    <SelectTrigger size="compact">
                      <SelectValue placeholder={gt`Add to open thread…`} />
                    </SelectTrigger>
                    <SelectPopup>
                      {openTargetThreads.map((thread) => (
                        <SelectItem
                          key={`${thread.environmentId}::${thread.id}`}
                          value={`${thread.environmentId}::${thread.id}`}
                        >
                          {thread.title}
                        </SelectItem>
                      ))}
                    </SelectPopup>
                  </Select>
                </div>
              ) : null}
            </div>

            <div className="flex flex-wrap items-center gap-1">
              <Button
                size="xs"
                variant={bulkReplyOpen ? "secondary" : "outline"}
                disabled={bulkBusy}
                onClick={() => setBulkReplyOpen((open) => !open)}
              >
                <SendIcon />
                <span>
                  <T>Notify all fixed</T>
                </span>
              </Button>
              <Button
                size="xs"
                variant="outline"
                disabled={bulkBusy}
                onClick={() => void handleBulkStatus("in_progress")}
              >
                <T>In progress</T>
              </Button>
              <Button
                size="xs"
                variant="outline"
                disabled={bulkBusy}
                onClick={() => void handleBulkStatus("done")}
              >
                <T>Done</T>
              </Button>
              <Button
                size="xs"
                variant="ghost-muted"
                disabled={bulkBusy}
                onClick={() => void handleBulkStatus("dismissed")}
              >
                <T>Dismiss</T>
              </Button>
            </div>

            {bulkReplyOpen ? (
              <form
                onSubmit={(event) => void handleBulkReplyResolve(event)}
                className="space-y-2 border-t border-border/70 pt-2"
              >
                <div className="flex flex-wrap items-center justify-between gap-1">
                  <div className="flex flex-wrap items-center gap-1">
                    {QUICK_REPLIES.map((template) => (
                      <Button
                        key={template.id}
                        size="xs"
                        variant="ghost-muted"
                        onClick={() => {
                          setBulkResolution(template.resolution);
                          setBulkReplyText(messages(template.text));
                        }}
                      >
                        {messages(template.label)}
                      </Button>
                    ))}
                  </div>
                  <div className="flex items-center gap-1.5">
                    <span className="text-2xs text-muted-foreground">
                      <T>Notify</T>
                    </span>
                    <Switch size="sm" checked={bulkNotify} onCheckedChange={setBulkNotify} />
                  </div>
                </div>
                {bulkNotify ? (
                  <Textarea
                    size="sm"
                    rows={2}
                    value={bulkReplyText}
                    onChange={(event) => setBulkReplyText(event.target.value)}
                    placeholder={gt`Reply sent to all selected notifiable players`}
                  />
                ) : null}
                <div className="flex justify-end gap-1.5">
                  <Button
                    size="xs"
                    variant="ghost-muted"
                    disabled={bulkBusy}
                    onClick={() => setBulkReplyOpen(false)}
                  >
                    <T>Cancel</T>
                  </Button>
                  <Button type="submit" size="xs" variant="default" disabled={bulkBusy}>
                    {bulkBusy ? <Spinner /> : <SendIcon />}
                    <span>
                      {bulkNotify
                        ? gt`Notify & mark fixed (${selectedBatchCount})`
                        : gt`Mark fixed (${selectedBatchCount})`}
                    </span>
                  </Button>
                </div>
              </form>
            ) : null}
          </div>
        ) : null}

        {bulkNotice ? <p className="text-2xs text-success-foreground">{bulkNotice}</p> : null}
      </div>

      <div className="min-h-0 flex-1 overflow-y-auto overscroll-contain scrollbar-gutter-both">
        {listError ? (
          <div className="p-4 text-xs text-destructive-foreground">{listError}</div>
        ) : listLoading && reports.length === 0 ? (
          <div className="flex justify-center p-10">
            <Spinner />
          </div>
        ) : filteredReports.length === 0 ? (
          <div className="p-8 text-center text-xs text-muted-foreground">
            <T>No feedback reports match these filters.</T>
          </div>
        ) : (
          <div className="divide-y divide-border/70">
            {filteredReports.map((report) => {
              const active = report.id === activeSelectedId;
              const checked = Boolean(selectedById[report.id]);
              const isOlder = isOlderBuildReport(report);
              const telemetry = parseFeedbackTelemetry(report.message);
              return (
                <div
                  key={report.id}
                  className={
                    active
                      ? checked
                        ? "flex items-start gap-2 border-l-2 border-l-primary bg-accent/65 px-2.5 py-2"
                        : "flex items-start gap-2 bg-accent/60 px-2.5 py-2"
                      : checked
                        ? "flex items-start gap-2 border-l-2 border-l-primary bg-primary/5 px-2.5 py-2 transition-colors hover:bg-accent/40"
                        : "flex items-start gap-2 px-2.5 py-2 transition-colors hover:bg-accent/35"
                  }
                >
                  <button
                    type="button"
                    aria-label={gt`Select report`}
                    aria-pressed={checked}
                    onClick={(event) => toggleChecked(report, event.shiftKey)}
                    className="-m-1 mt-0 shrink-0 p-1 text-muted-foreground hover:text-foreground"
                  >
                    {checked ? (
                      <CheckSquareIcon className="size-4 text-primary" />
                    ) : (
                      <SquareIcon className="size-4 opacity-60" />
                    )}
                  </button>
                  <button
                    type="button"
                    onClick={() => setSelectedId(report.id)}
                    className="flex min-w-0 flex-1 flex-col gap-0.5 text-left"
                  >
                    <div className="flex items-center gap-1">
                      <Badge variant={statusVariant(report.status)} size="sm">
                        {messages(STATUS_LABELS[report.status])}
                      </Badge>
                      <Badge variant={priorityVariant(report.priority)} size="sm">
                        {report.priority}
                      </Badge>
                      <Badge variant="outline" size="sm">
                        {report.category}
                      </Badge>
                      {telemetry.deviceKind === "mobile" ? (
                        <SmartphoneIcon className="size-3 shrink-0 text-muted-foreground" />
                      ) : telemetry.deviceKind === "desktop" ? (
                        <MonitorIcon className="size-3 shrink-0 text-muted-foreground" />
                      ) : null}
                      {isOlder ? (
                        <Badge variant="warning" size="sm">
                          <T>Older</T>
                        </Badge>
                      ) : null}
                      {report.hasScreenshot ? (
                        <ImageIcon className="size-3 shrink-0 text-muted-foreground" />
                      ) : null}
                      <span className="ml-auto shrink-0 text-2xs text-muted-foreground tabular-nums">
                        {formatRelativeTime(report.createdAt)}
                      </span>
                    </div>
                    <div className="truncate text-xs font-medium text-foreground">
                      {report.submitter}
                      {report.path ? (
                        <span className="ml-1.5 font-mono text-2xs font-normal text-muted-foreground">
                          {report.path}
                        </span>
                      ) : null}
                    </div>
                    <p className="line-clamp-2 text-xs leading-snug text-muted-foreground">
                      {telemetry.cleanMessage}
                    </p>
                  </button>
                </div>
              );
            })}
          </div>
        )}
      </div>

      <div className="flex shrink-0 items-center justify-between border-t border-border/70 px-2.5 py-1.5 text-xs text-muted-foreground">
        <span className="tabular-nums">{gt`${total} total · p.${page} · J/K nav · X select · F fix`}</span>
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

  const detailPane = (
    <div className="flex min-h-0 flex-1 flex-col overflow-hidden">
      {props.compact ? (
        <div className="flex items-center gap-2 border-b border-border/70 px-3 py-2">
          <Button size="xs" variant="ghost-muted" onClick={() => setSelectedId(null)}>
            <ArrowLeftIcon />
            <span>
              <T>Back to inbox</T>
            </span>
          </Button>
        </div>
      ) : null}

      {detailLoading && !selectedReport ? (
        <div className="flex flex-1 items-center justify-center p-8">
          <Spinner />
        </div>
      ) : detailError ? (
        <div className="p-6 text-xs text-destructive-foreground">{detailError}</div>
      ) : !selectedReport ? (
        <div className="flex flex-1 items-center justify-center p-8 text-xs text-muted-foreground">
          <T>Select a feedback report to inspect or reply.</T>
        </div>
      ) : (
        <div className="min-h-0 flex-1 overflow-y-auto overscroll-contain scrollbar-gutter-both p-3.5">
          <div className="mx-auto flex max-w-none flex-col gap-3">
            <div className="flex flex-wrap items-start justify-between gap-2.5">
              <div className="min-w-0 flex-1 space-y-1.5">
                <div className="flex flex-wrap items-center gap-1.5">
                  <Badge variant={statusVariant(selectedReport.status)}>
                    {messages(STATUS_LABELS[selectedReport.status])}
                  </Badge>
                  <Badge variant={priorityVariant(selectedReport.priority)}>
                    {selectedReport.priority}
                  </Badge>
                  <Badge variant="outline">{selectedReport.category}</Badge>
                  {isSelectedOlderBuild ? (
                    <Badge variant="warning" size="sm">
                      <T>Older build</T>
                    </Badge>
                  ) : selectedReport.cloudflareVersion || selectedReport.clientBuild ? (
                    <Badge variant="success" size="sm">
                      <T>Latest build</T>
                    </Badge>
                  ) : null}
                  <span className="font-mono text-2xs text-muted-foreground">
                    v{selectedReport.version}
                  </span>
                </div>
                <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-sm font-semibold text-foreground">
                  <span>{selectedReport.submitter}</span>
                  <span className="text-xs font-normal text-muted-foreground">
                    {formatShortDateTime(selectedReport.createdAt)}
                  </span>
                </div>
                <div className="font-mono text-2xs text-muted-foreground">{selectedReport.id}</div>
              </div>

              <div className="flex flex-wrap items-center gap-1.5">
                <Button
                  size="xs"
                  variant={selectedById[selectedReport.id] ? "secondary" : "outline"}
                  onClick={() => toggleChecked(selectedReport, false)}
                >
                  {selectedById[selectedReport.id] ? <CheckSquareIcon /> : <PlusIcon />}
                  <span>
                    {selectedById[selectedReport.id] ? <T>In batch</T> : <T>Add to batch</T>}
                  </span>
                </Button>
                <Button
                  size="xs"
                  variant="default"
                  disabled={launchingThread}
                  onClick={() => void handleFixInThread([selectedReport], "fix")}
                >
                  {launchingThread ? <Spinner /> : <MessageSquarePlusIcon />}
                  <span>
                    <T>Fix in thread</T>
                  </span>
                </Button>
                <Button
                  size="xs"
                  variant="outline"
                  disabled={launchingThread}
                  onClick={() => void handleFixInThread([selectedReport], "investigate")}
                >
                  <T>Investigate</T>
                </Button>
                <Button
                  size="xs"
                  variant="outline"
                  disabled={launchingThread}
                  onClick={() => void handleFixInThread([selectedReport], "repro-test")}
                >
                  <T>Repro + test</T>
                </Button>
                <Button
                  size="xs"
                  variant="outline"
                  disabled={launchingThread}
                  onClick={() => void handleFixInThread([selectedReport], "data-fix")}
                >
                  <T>Data fix</T>
                </Button>
                {openTargetThreads.length > 0 ? (
                  <div className="w-44">
                    <Select
                      value=""
                      onValueChange={(value) => {
                        if (value) void handleSendToOpenThread([selectedReport], value);
                      }}
                    >
                      <SelectTrigger size="compact">
                        <SelectValue placeholder={gt`Send to open thread…`} />
                      </SelectTrigger>
                      <SelectPopup>
                        {openTargetThreads.map((thread) => (
                          <SelectItem
                            key={`${thread.environmentId}::${thread.id}`}
                            value={`${thread.environmentId}::${thread.id}`}
                          >
                            {thread.title}
                          </SelectItem>
                        ))}
                      </SelectPopup>
                    </Select>
                  </div>
                ) : null}
                {selectedReport.accountId ? (
                  <>
                    <Button
                      size="xs"
                      variant={rewardDrawerOpen ? "secondary" : "outline"}
                      onClick={() => setRewardDrawerOpen((open) => !open)}
                    >
                      <GiftIcon />
                      <span>
                        <T>Reward</T>
                      </span>
                    </Button>
                    <Button
                      size="xs"
                      variant="outline"
                      onClick={() => props.onOpenPlayer(selectedReport.accountId!)}
                    >
                      <UserIcon />
                      <span>
                        <T>Player</T>
                      </span>
                    </Button>
                  </>
                ) : null}
                <Button
                  size="xs"
                  variant="ghost-muted"
                  onClick={() => props.onOpenAudit(selectedReport.id)}
                >
                  <HistoryIcon />
                  <span>
                    <T>Audit</T>
                  </span>
                </Button>
              </div>
            </div>

            <div className="grid grid-cols-1 items-start gap-3 xl:grid-cols-12">
              <div className="space-y-3 xl:col-span-7">
                {(() => {
                  const telemetry = parseFeedbackTelemetry(selectedReport.message);
                  return (
                    <div className="rounded-lg border border-border bg-card p-3.5">
                      <p className="whitespace-pre-wrap text-sm leading-relaxed text-foreground">
                        {telemetry.cleanMessage}
                      </p>
                      {telemetry.rawTag ? (
                        <div className="mt-2.5 flex flex-wrap items-center gap-1.5">
                          {telemetry.deviceKind ? (
                            <Badge variant="secondary" size="sm">
                              {telemetry.deviceKind === "mobile" ? (
                                <SmartphoneIcon />
                              ) : (
                                <MonitorIcon />
                              )}
                              <span>
                                {telemetry.deviceKind === "mobile" ? (
                                  <T>Mobile touch</T>
                                ) : (
                                  <T>Desktop</T>
                                )}
                              </span>
                            </Badge>
                          ) : null}
                          {telemetry.viewport ? (
                            <Badge variant="outline" size="sm">
                              {telemetry.viewport}
                            </Badge>
                          ) : null}
                          {telemetry.browser ? (
                            <Badge variant="outline" size="sm">
                              {telemetry.browser}
                            </Badge>
                          ) : null}
                          {telemetry.appHash ? (
                            <Badge variant="outline" size="sm">
                              {telemetry.appHash}
                            </Badge>
                          ) : null}
                          {telemetry.contextLabel ? (
                            <Badge variant="info" size="sm">
                              {telemetry.contextLabel}
                            </Badge>
                          ) : null}
                        </div>
                      ) : null}
                      <div className="mt-3 flex flex-wrap gap-x-4 gap-y-1 border-t border-border/70 pt-2.5 text-2xs text-muted-foreground">
                        {selectedReport.path ? (
                          <span className="flex items-center gap-1 font-mono">
                            <ExternalLinkIcon className="size-3" />
                            {selectedReport.path}
                          </span>
                        ) : null}
                        {selectedReport.clientBuild ? (
                          <span className="font-mono">{gt`build ${selectedReport.clientBuild}`}</span>
                        ) : null}
                        {selectedReport.cloudflareVersion ? (
                          <span className="font-mono">
                            {gt`cf ${selectedReport.cloudflareVersion.slice(0, 12)}`}
                          </span>
                        ) : null}
                        {selectedReport.respondedAt ? (
                          <span>
                            {gt`Replied ${formatShortDateTime(selectedReport.respondedAt)}`}
                          </span>
                        ) : null}
                        {selectedReport.readAt ? (
                          <span>
                            {gt`Read by player ${formatShortDateTime(selectedReport.readAt)}`}
                          </span>
                        ) : null}
                      </div>
                    </div>
                  );
                })()}

                {selectedReport.hasScreenshot ? (
                  <FeedbackScreenshotPreview reportId={selectedReport.id} />
                ) : null}

                {selectedReport.adminMessage ? (
                  <div className="rounded-lg border border-border/80 bg-muted/40 p-3">
                    <div className="flex items-center gap-2 text-xs font-medium text-foreground">
                      <span>
                        <T>Previous reply sent to player</T>
                      </span>
                      {selectedReport.resolutionType ? (
                        <Badge variant="success" size="sm">
                          {selectedReport.resolutionType}
                        </Badge>
                      ) : null}
                    </div>
                    <p className="mt-1 whitespace-pre-wrap text-xs text-muted-foreground">
                      {selectedReport.adminMessage}
                    </p>
                  </div>
                ) : null}
              </div>

              <div className="space-y-3 xl:col-span-5">
                {rewardDrawerOpen && selectedReport.accountId ? (
                  <RewardReporterDrawer
                    accountId={selectedReport.accountId}
                    submitter={selectedReport.submitter}
                    reportId={selectedReport.id}
                    onClose={() => setRewardDrawerOpen(false)}
                    onRewarded={(summary) => {
                      setRewardDrawerOpen(false);
                      setSaveNotice(summary);
                      if (selectedReport.canNotify && editMessage.trim().length === 0) {
                        setEditStatus("done");
                        setEditNotify(true);
                        setEditResolution("answered");
                        setEditMessage(
                          gt`Thanks for reporting this. We added a reward to your account.`,
                        );
                      }
                      props.onMutated();
                    }}
                  />
                ) : null}

                <form
                  onSubmit={(event) => void handleSaveReport(event)}
                  className="space-y-2.5 rounded-lg border border-border bg-card p-3"
                >
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="text-xs font-medium text-foreground">
                      <T>Triage & reply</T>
                    </span>
                    {selectedReport.canNotify ? (
                      <div className="flex flex-wrap items-center gap-1">
                        {QUICK_REPLIES.map((template) => (
                          <Button
                            key={template.id}
                            size="xs"
                            variant="ghost-muted"
                            onClick={() => {
                              setEditStatus("done");
                              setEditNotify(true);
                              setEditResolution(template.resolution);
                              setEditMessage(messages(template.text));
                            }}
                          >
                            {messages(template.label)}
                          </Button>
                        ))}
                      </div>
                    ) : null}
                  </div>

                  <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                    <div className="space-y-1">
                      <span className="text-2xs font-medium text-muted-foreground">
                        <T>Status</T>
                      </span>
                      <Select
                        value={editStatus}
                        onValueChange={(value) => {
                          if (value) setEditStatus(value as FeedbackStatus);
                        }}
                      >
                        <SelectTrigger size="sm">
                          <SelectValue />
                        </SelectTrigger>
                        <SelectPopup>
                          <SelectItem value="new">
                            <T>New</T>
                          </SelectItem>
                          <SelectItem value="in_progress">
                            <T>In progress</T>
                          </SelectItem>
                          <SelectItem value="on_hold">
                            <T>On hold</T>
                          </SelectItem>
                          <SelectItem value="done">
                            <T>Done</T>
                          </SelectItem>
                          <SelectItem value="dismissed">
                            <T>Dismissed</T>
                          </SelectItem>
                        </SelectPopup>
                      </Select>
                    </div>

                    <div className="space-y-1">
                      <span className="text-2xs font-medium text-muted-foreground">
                        <T>Priority</T>
                      </span>
                      <Select
                        value={editPriority}
                        onValueChange={(value) => {
                          if (value) setEditPriority(value as FeedbackPriority);
                        }}
                      >
                        <SelectTrigger size="sm">
                          <SelectValue />
                        </SelectTrigger>
                        <SelectPopup>
                          <SelectItem value="low">
                            <T>Low</T>
                          </SelectItem>
                          <SelectItem value="normal">
                            <T>Normal</T>
                          </SelectItem>
                          <SelectItem value="high">
                            <T>High</T>
                          </SelectItem>
                          <SelectItem value="urgent">
                            <T>Urgent</T>
                          </SelectItem>
                        </SelectPopup>
                      </Select>
                    </div>
                  </div>

                  <div className="space-y-1">
                    <span className="text-2xs font-medium text-muted-foreground">
                      <T>Internal note (owner-only)</T>
                    </span>
                    <Textarea
                      size="sm"
                      rows={2}
                      placeholder={gt`Notes for yourself (never shown to players)`}
                      value={editInternalNote}
                      onChange={(event) => setEditInternalNote(event.target.value)}
                    />
                  </div>

                  {editStatus === "done" ? (
                    <div className="space-y-2.5 rounded-md border border-border/70 bg-muted/35 p-3">
                      <div className="flex items-center justify-between gap-2">
                        <div>
                          <div className="text-xs font-medium text-foreground">
                            <T>Notify submitter in-app</T>
                          </div>
                          <div className="text-2xs text-muted-foreground">
                            {selectedReport.canNotify ? (
                              <T>Shows your reply message next time they open 256teams.</T>
                            ) : (
                              <T>
                                This older report has no return address; save without a player
                                reply.
                              </T>
                            )}
                          </div>
                        </div>
                        <Switch
                          size="sm"
                          checked={selectedReport.canNotify && editNotify}
                          disabled={!selectedReport.canNotify}
                          onCheckedChange={setEditNotify}
                        />
                      </div>

                      {selectedReport.canNotify && editNotify ? (
                        <>
                          <div className="space-y-1">
                            <span className="text-2xs font-medium text-muted-foreground">
                              <T>Reply badge</T>
                            </span>
                            <Select
                              value={editResolution}
                              onValueChange={(value) => {
                                if (value) setEditResolution(value as FeedbackResolutionType);
                              }}
                            >
                              <SelectTrigger size="sm">
                                <SelectValue />
                              </SelectTrigger>
                              <SelectPopup>
                                <SelectItem value="fixed">
                                  <T>Fixed</T>
                                </SelectItem>
                                <SelectItem value="added">
                                  <T>Added</T>
                                </SelectItem>
                                <SelectItem value="answered">
                                  <T>Answered</T>
                                </SelectItem>
                              </SelectPopup>
                            </Select>
                          </div>
                          <div className="space-y-1">
                            <span className="text-2xs font-medium text-muted-foreground">
                              <T>Player message (3-600 chars)</T>
                            </span>
                            <Textarea
                              size="sm"
                              rows={3}
                              placeholder={gt`Thanks for reporting. This is fixed in the latest update.`}
                              value={editMessage}
                              onChange={(event) => setEditMessage(event.target.value)}
                            />
                          </div>
                        </>
                      ) : null}
                    </div>
                  ) : null}

                  <div className="space-y-1">
                    <span className="text-2xs font-medium text-muted-foreground">
                      <T>Audit reason (optional, auto-filled if blank)</T>
                    </span>
                    <Input
                      size="sm"
                      placeholder={gt`Reason logged to admin audit history`}
                      value={editReason}
                      onChange={(event) => setEditReason(event.target.value)}
                    />
                  </div>

                  {saveError ? (
                    <p className="text-xs text-destructive-foreground">{saveError}</p>
                  ) : null}
                  {saveNotice ? (
                    <p className="text-xs text-success-foreground">{saveNotice}</p>
                  ) : null}

                  <div className="flex justify-end">
                    <Button type="submit" size="sm" variant="default" disabled={saving}>
                      {saving ? <Spinner /> : <SendIcon />}
                      <span>
                        {editStatus === "done" && editNotify && selectedReport.canNotify ? (
                          <T>Save & notify player</T>
                        ) : (
                          <T>Save changes</T>
                        )}
                      </span>
                    </Button>
                  </div>
                </form>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );

  return (
    <div className="flex min-h-0 flex-1 overflow-hidden">
      {showDetailOnly ? null : wideFilterRail}
      {showDetailOnly ? null : listPane}
      {showListOnly ? null : detailPane}
    </div>
  );
}
