import { T, useGT } from "gt-react";
import {
  HistoryIcon,
  LayoutDashboardIcon,
  LogOutIcon,
  MessageSquareWarningIcon,
  RefreshCwIcon,
  RotateCcwIcon,
  ShieldAlertIcon,
  ShieldCheckIcon,
  TargetIcon,
  UsersIcon,
} from "lucide-react";
import { useEffect, useState } from "react";

import { Badge } from "~/components/ui/badge";
import { Button } from "~/components/ui/button";
import { Spinner } from "~/components/ui/spinner";

import { TeamsAdminAuditView } from "./TeamsAdminAuditView";
import { TeamsAdminAuthGate } from "./TeamsAdminAuthGate";
import { publishTeamsAdminOpenCount } from "./teamsAdminBadge";
import { useTeamsAdminNavRequest } from "./teamsAdminThreadLinks";
import {
  type DashboardOverviewResponse,
  type TeamsAdminAuthStatus,
  teamsAdminClient,
} from "./teamsAdminClient";
import { TeamsAdminFeedbackView } from "./TeamsAdminFeedbackView";
import { TeamsAdminModerationRulesView } from "./TeamsAdminModerationRulesView";
import { TeamsAdminOverviewView } from "./TeamsAdminOverviewView";
import { TeamsAdminPlayersView } from "./TeamsAdminPlayersView";
import { TeamsAdminPredictorView } from "./TeamsAdminPredictorView";

export type TeamsAdminTab = "feedback" | "predictor" | "overview" | "players" | "rules" | "audit";

interface TeamsAdminWorkspaceProps {
  readonly mode: "page" | "panel";
  readonly initialTab?: TeamsAdminTab;
}

interface AuthFetchState {
  readonly tick: number;
  readonly status: TeamsAdminAuthStatus | null;
  readonly error: string | null;
}

interface OverviewFetchState {
  readonly key: string;
  readonly data: DashboardOverviewResponse | null;
  readonly error: string | null;
}

export function TeamsAdminWorkspace(props: TeamsAdminWorkspaceProps) {
  const gt = useGT();
  const compact = props.mode === "panel";
  const restoreBundledFrontend =
    typeof window !== "undefined" && window.desktopBridge?.isCustomFrontend?.() === true
      ? window.desktopBridge.restoreBundledFrontend
      : undefined;

  const [authTick, setAuthTick] = useState(1);
  const [authState, setAuthState] = useState<AuthFetchState>({
    tick: 0,
    status: null,
    error: null,
  });
  const [signingOut, setSigningOut] = useState(false);

  const [activeTab, setActiveTab] = useState<TeamsAdminTab>(props.initialTab ?? "feedback");
  const [overviewTick, setOverviewTick] = useState(1);
  const [overviewState, setOverviewState] = useState<OverviewFetchState>({
    key: "",
    data: null,
    error: null,
  });

  const [deepLinkReportId, setDeepLinkReportId] = useState<string | null>(null);
  const [deepLinkTargetThreadId, setDeepLinkTargetThreadId] = useState<string | null>(null);
  const [deepLinkAccountId, setDeepLinkAccountId] = useState<string | null>(null);
  const [auditTarget, setAuditTarget] = useState<string | undefined>(undefined);
  const navRequest = useTeamsAdminNavRequest();
  const [handledNavSeq, setHandledNavSeq] = useState(0);

  if (navRequest && navRequest.seq !== handledNavSeq) {
    setHandledNavSeq(navRequest.seq);
    setActiveTab(navRequest.tab);
    if (navRequest.reportId !== undefined) {
      setDeepLinkReportId(navRequest.reportId);
    }
    if (navRequest.targetThreadId !== undefined) {
      setDeepLinkTargetThreadId(navRequest.targetThreadId);
    }
  }

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- checks persisted 256teams owner auth session on mount and retry
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .getAuthStatus(controller.signal)
      .then((status) => setAuthState({ tick: authTick, status, error: null }))
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setAuthState((current) => ({
          tick: authTick,
          status: current.status,
          error: cause instanceof Error ? cause.message : gt`Could not connect to T3 Code server.`,
        }));
      });
    return () => controller.abort();
  }, [authTick, gt]);

  const authLoading = authState.tick !== authTick;
  const authStatus = authState.status;
  const authError = authState.error;
  const overviewKey = authStatus?.authenticated ? `auth:${overviewTick}` : null;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- keeps overview metrics and open feedback badge synced while authenticated
  useEffect(() => {
    if (!overviewKey) return;
    const controller = new AbortController();
    void teamsAdminClient
      .getOverview(controller.signal)
      .then((data) => {
        setOverviewState({ key: overviewKey, data, error: null });
        const open =
          (data.feedback.new ?? 0) +
          (data.feedback.in_progress ?? 0) +
          (data.feedback.on_hold ?? 0);
        publishTeamsAdminOpenCount(open);
      })
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setOverviewState((current) => ({
          key: overviewKey,
          data: current.data,
          error: cause instanceof Error ? cause.message : gt`Could not load overview.`,
        }));
      });
    return () => controller.abort();
  }, [overviewKey, gt]);

  const overview = authStatus?.authenticated ? overviewState.data : null;
  const overviewLoading = overviewKey !== null && overviewState.key !== overviewKey;
  const overviewError = authStatus?.authenticated ? overviewState.error : null;

  async function handleSignOut() {
    setSigningOut(true);
    await teamsAdminClient.logout().catch(() => undefined);
    setSigningOut(false);
    setOverviewState({ key: "", data: null, error: null });
    publishTeamsAdminOpenCount(null);
    setAuthState((current) => ({
      tick: authTick,
      status: {
        authenticated: false,
        baseUrl: current.status?.baseUrl ?? "https://www.256teams.com",
      },
      error: null,
    }));
  }

  function openFeedbackReport(reportId?: string) {
    if (reportId) setDeepLinkReportId(reportId);
    setActiveTab("feedback");
  }

  function openPlayerAccount(accountId: string) {
    setDeepLinkAccountId(accountId);
    setActiveTab("players");
  }

  function openAuditTarget(targetId: string) {
    setAuditTarget(targetId);
    setActiveTab("audit");
  }

  if (authLoading && !authStatus) {
    return (
      <div className="flex h-full min-h-0 flex-1 items-center justify-center bg-background text-muted-foreground">
        <Spinner />
      </div>
    );
  }

  if (authError && !authStatus) {
    return (
      <div className="flex h-full min-h-0 flex-1 flex-col items-center justify-center gap-3 bg-background p-6 text-center">
        <p className="max-w-md text-sm text-destructive-foreground">{authError}</p>
        <div className="flex flex-wrap items-center justify-center gap-2">
          <Button size="sm" variant="outline" onClick={() => setAuthTick((tick) => tick + 1)}>
            <T>Retry</T>
          </Button>
          {restoreBundledFrontend ? (
            <Button size="sm" variant="ghost-muted" onClick={() => void restoreBundledFrontend()}>
              <RotateCcwIcon />
              <span>
                <T>Restore stock T3 UI</T>
              </span>
            </Button>
          ) : null}
        </div>
      </div>
    );
  }

  if (!authStatus?.authenticated) {
    return (
      <div className="flex h-full min-h-0 flex-1 flex-col bg-background text-foreground">
        <TeamsAdminAuthGate
          baseUrl={authStatus?.baseUrl ?? "https://www.256teams.com"}
          initialError={authStatus?.error}
          compact={compact}
          onAuthenticated={(status) => {
            setAuthState({ tick: authTick, status, error: null });
            setOverviewTick((tick) => tick + 1);
          }}
        />
      </div>
    );
  }

  const openFeedbackCount = overview
    ? (overview.feedback.new ?? 0) +
      (overview.feedback.in_progress ?? 0) +
      (overview.feedback.on_hold ?? 0)
    : null;

  const tabs: ReadonlyArray<{
    readonly id: TeamsAdminTab;
    readonly label: string;
    readonly icon: typeof MessageSquareWarningIcon;
    readonly count?: number | null;
  }> = [
    {
      id: "feedback",
      label: gt`Feedback`,
      icon: MessageSquareWarningIcon,
      count: openFeedbackCount,
    },
    { id: "predictor", label: gt`Predictor`, icon: TargetIcon },
    { id: "overview", label: gt`Overview`, icon: LayoutDashboardIcon },
    { id: "players", label: gt`Players`, icon: UsersIcon },
    { id: "rules", label: compact ? gt`Rules` : gt`Username rules`, icon: ShieldAlertIcon },
    { id: "audit", label: gt`Audit`, icon: HistoryIcon },
  ];

  return (
    <div className="flex h-full min-h-0 flex-1 flex-col overflow-hidden bg-background text-foreground">
      <header
        className={
          compact
            ? "flex shrink-0 flex-col gap-1.5 border-b border-border/70 px-3 py-2"
            : "flex shrink-0 flex-wrap items-center justify-between gap-2 border-b border-border/70 px-3 py-1.5"
        }
      >
        <div className="flex min-w-0 flex-wrap items-center gap-2">
          <div className="flex min-w-0 items-center gap-1.5">
            <ShieldCheckIcon className="size-4 shrink-0 text-muted-foreground" />
            <h1 className="truncate text-xs font-semibold tracking-tight text-foreground">
              <T>256teams Admin</T>
            </h1>
            {authStatus.owner ? (
              <Badge variant="secondary" size="sm">
                @{authStatus.owner.username}
              </Badge>
            ) : null}
          </div>

          {!compact ? <span className="h-4 w-px bg-border/80" aria-hidden="true" /> : null}

          <nav
            className="flex flex-wrap items-center gap-1"
            aria-label={gt`256teams Admin sections`}
          >
            {tabs.map((tab) => {
              const Icon = tab.icon;
              return (
                <Button
                  key={tab.id}
                  size="xs"
                  variant={activeTab === tab.id ? "secondary" : "ghost-muted"}
                  onClick={() => setActiveTab(tab.id)}
                >
                  <Icon />
                  <span>{tab.label}</span>
                  {tab.count !== undefined && tab.count !== null && tab.count > 0 ? (
                    <Badge variant="info" size="sm">
                      {tab.count}
                    </Badge>
                  ) : null}
                </Button>
              );
            })}
          </nav>
        </div>

        <div className="flex shrink-0 items-center gap-1">
          {restoreBundledFrontend ? (
            <Button size="xs" variant="ghost-muted" onClick={() => void restoreBundledFrontend()}>
              <RotateCcwIcon />
              {!compact ? (
                <span>
                  <T>Stock UI</T>
                </span>
              ) : null}
            </Button>
          ) : null}
          <Button
            size="icon-xs"
            variant="ghost-muted"
            aria-label={gt`Refresh overview`}
            onClick={() => setOverviewTick((tick) => tick + 1)}
            disabled={overviewLoading}
          >
            <RefreshCwIcon />
          </Button>
          <Button
            size="xs"
            variant="ghost-muted"
            disabled={signingOut}
            onClick={() => void handleSignOut()}
          >
            {signingOut ? <Spinner /> : <LogOutIcon />}
            {!compact ? (
              <span>
                <T>Sign out</T>
              </span>
            ) : null}
          </Button>
        </div>
      </header>

      <div className="flex min-h-0 flex-1 overflow-hidden">
        {activeTab === "feedback" ? (
          <TeamsAdminFeedbackView
            key={deepLinkReportId ? `report:${deepLinkReportId}` : "feedback"}
            compact={compact}
            initialReportId={deepLinkReportId}
            targetThreadId={deepLinkTargetThreadId}
            onClearTargetThread={() => setDeepLinkTargetThreadId(null)}
            onOpenPlayer={openPlayerAccount}
            onOpenAudit={openAuditTarget}
            onMutated={() => setOverviewTick((tick) => tick + 1)}
          />
        ) : activeTab === "predictor" ? (
          <TeamsAdminPredictorView
            compact={compact}
            onOpenPlayer={openPlayerAccount}
            onOpenFeedback={() => setActiveTab("feedback")}
          />
        ) : activeTab === "overview" ? (
          <TeamsAdminOverviewView
            overview={overview}
            loading={overviewLoading}
            error={overviewError}
            compact={compact}
            onRetry={() => setOverviewTick((tick) => tick + 1)}
            onOpenFeedback={openFeedbackReport}
            onOpenPlayers={() => setActiveTab("players")}
            onOpenAudit={() => {
              setAuditTarget(undefined);
              setActiveTab("audit");
            }}
          />
        ) : activeTab === "players" ? (
          <TeamsAdminPlayersView
            compact={compact}
            initialAccountId={deepLinkAccountId}
            onOpenAudit={openAuditTarget}
            onOpenFeedback={openFeedbackReport}
            onMutated={() => setOverviewTick((tick) => tick + 1)}
          />
        ) : activeTab === "rules" ? (
          <TeamsAdminModerationRulesView />
        ) : (
          <TeamsAdminAuditView
            key={auditTarget ?? "all"}
            initialTarget={auditTarget}
            onOpenPlayer={openPlayerAccount}
            onOpenFeedback={openFeedbackReport}
          />
        )}
      </div>
    </div>
  );
}
