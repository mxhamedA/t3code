import { T, useGT } from "gt-react";
import {
  ActivityIcon,
  ArrowUpRightIcon,
  BellIcon,
  CoinsIcon,
  CrownIcon,
  DatabaseIcon,
  GemIcon,
  HistoryIcon,
  MessageSquareWarningIcon,
  ShieldIcon,
  UsersIcon,
} from "lucide-react";
import { useEffect, useState } from "react";

import { Badge } from "~/components/ui/badge";
import { Button } from "~/components/ui/button";
import { Spinner } from "~/components/ui/spinner";

import {
  type DashboardOverviewResponse,
  type FeedbackReport,
  formatCompactNumber,
  formatRelativeTime,
  type PushSettingsResponse,
  teamsAdminClient,
} from "./teamsAdminClient";

interface TeamsAdminOverviewViewProps {
  readonly overview: DashboardOverviewResponse | null;
  readonly loading: boolean;
  readonly error: string | null;
  readonly compact: boolean;
  readonly onRetry: () => void;
  readonly onOpenFeedback: (reportId?: string) => void;
  readonly onOpenPlayers: () => void;
  readonly onOpenAudit: () => void;
}

function priorityBadgeVariant(priority: FeedbackReport["priority"]) {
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

function statusBadgeVariant(status: FeedbackReport["status"]) {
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

export function TeamsAdminOverviewView(props: TeamsAdminOverviewViewProps) {
  const gt = useGT();
  const [pushSettings, setPushSettings] = useState<PushSettingsResponse | null>(null);

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- loads owner web-push configuration badge once on mount
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .getPushSettings(controller.signal)
      .then((settings) => setPushSettings(settings))
      .catch(() => undefined);
    return () => controller.abort();
  }, []);

  if (props.loading && !props.overview) {
    return (
      <div className="flex flex-1 items-center justify-center p-8 text-muted-foreground">
        <Spinner />
      </div>
    );
  }

  if (props.error && !props.overview) {
    return (
      <div className="flex flex-1 flex-col items-center justify-center gap-3 p-6 text-center">
        <p className="text-sm text-destructive-foreground">{props.error}</p>
        <Button size="sm" variant="outline" onClick={props.onRetry}>
          <T>Try again</T>
        </Button>
      </div>
    );
  }

  const overview = props.overview;
  if (!overview) return null;

  const openFeedbackCount =
    (overview.feedback.new ?? 0) +
    (overview.feedback.in_progress ?? 0) +
    (overview.feedback.on_hold ?? 0);

  const metrics = [
    {
      label: gt`Open feedback`,
      value: formatCompactNumber(openFeedbackCount),
      detail: gt`${overview.feedback.new ?? 0} new`,
      icon: MessageSquareWarningIcon,
      onClick: () => props.onOpenFeedback(),
    },
    {
      label: gt`Players`,
      value: formatCompactNumber(overview.totals.players),
      detail: gt`${formatCompactNumber(overview.totals.clubs)} clubs`,
      icon: UsersIcon,
      onClick: props.onOpenPlayers,
    },
    {
      label: gt`Active members`,
      value: formatCompactNumber(overview.totals.members),
      detail: gt`Paid & gifted`,
      icon: CrownIcon,
      onClick: props.onOpenPlayers,
    },
    {
      label: gt`Gems in circulation`,
      value: formatCompactNumber(overview.totals.gems),
      detail: gt`Club wallets`,
      icon: GemIcon,
    },
    {
      label: gt`Coins in circulation`,
      value: formatCompactNumber(overview.totals.coins),
      detail: gt`Account ledger`,
      icon: CoinsIcon,
    },
    {
      label: gt`Audit changes`,
      value: formatCompactNumber(overview.totals.changes),
      detail: gt`Owner log`,
      icon: HistoryIcon,
      onClick: props.onOpenAudit,
    },
  ];

  const statusBreakdown = [
    { key: "new", label: gt`New`, count: overview.feedback.new ?? 0, variant: "info" as const },
    {
      key: "in_progress",
      label: gt`In progress`,
      count: overview.feedback.in_progress ?? 0,
      variant: "warning" as const,
    },
    {
      key: "on_hold",
      label: gt`On hold`,
      count: overview.feedback.on_hold ?? 0,
      variant: "secondary" as const,
    },
    {
      key: "done",
      label: gt`Done`,
      count: overview.feedback.done ?? 0,
      variant: "success" as const,
    },
    {
      key: "dismissed",
      label: gt`Dismissed`,
      count: overview.feedback.dismissed ?? 0,
      variant: "outline" as const,
    },
  ];

  const routeCounts = new Map<string, number>();
  const categoryCounts = new Map<string, number>();
  for (const report of overview.recent) {
    const cat = report.category.trim() || "general";
    categoryCounts.set(cat, (categoryCounts.get(cat) ?? 0) + 1);
    const cleanPath = report.path?.trim();
    if (cleanPath) {
      routeCounts.set(cleanPath, (routeCounts.get(cleanPath) ?? 0) + 1);
    }
  }
  const topRoutes = [...routeCounts.entries()]
    .toSorted((left, right) => right[1] - left[1] || left[0].localeCompare(right[0]))
    .slice(0, 6);
  const topCategories = [...categoryCounts.entries()].toSorted(
    (left, right) => right[1] - left[1] || left[0].localeCompare(right[0]),
  );

  return (
    <div className="min-h-0 flex-1 overflow-y-auto scrollbar-gutter-both p-4">
      <div className="mx-auto flex max-w-5xl flex-col gap-5">
        <div
          className={
            props.compact ? "grid grid-cols-2 gap-2.5" : "grid grid-cols-2 gap-3 lg:grid-cols-3"
          }
        >
          {metrics.map((metric) => {
            const Icon = metric.icon;
            const clickable = metric.onClick !== undefined;
            const content = (
              <>
                <div className="flex items-center justify-between gap-2 text-xs text-muted-foreground">
                  <span className="truncate">{metric.label}</span>
                  <Icon className="size-3.5 shrink-0 opacity-75" />
                </div>
                <div className="mt-2 text-xl font-semibold tracking-tight text-foreground tabular-nums">
                  {metric.value}
                </div>
                <div className="mt-0.5 text-2xs text-muted-foreground">{metric.detail}</div>
              </>
            );
            return clickable ? (
              <button
                key={metric.label}
                type="button"
                onClick={metric.onClick}
                className="group flex flex-col rounded-lg border border-border bg-card p-3.5 text-left transition-colors hover:border-border/90 hover:bg-accent/40"
              >
                {content}
              </button>
            ) : (
              <div
                key={metric.label}
                className="flex flex-col rounded-lg border border-border bg-card p-3.5"
              >
                {content}
              </div>
            );
          })}
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-border bg-card px-3.5 py-2.5">
          <div className="flex flex-wrap items-center gap-2">
            <span className="flex items-center gap-1.5 text-xs font-medium text-muted-foreground">
              <ActivityIcon className="size-3.5" />
              <T>Feedback queue</T>
            </span>
            {statusBreakdown.map((entry) => (
              <Badge key={entry.key} variant={entry.variant} size="sm">
                <span>{entry.label}</span>
                <span className="tabular-nums">{entry.count}</span>
              </Badge>
            ))}
          </div>
          <div className="flex items-center gap-2 text-xs text-muted-foreground">
            <Badge variant={overview.services.database ? "success" : "error"} size="sm">
              <DatabaseIcon />
              <span>
                <T>D1</T>
              </span>
            </Badge>
            <Badge variant={overview.services.discord ? "success" : "outline"} size="sm">
              <ShieldIcon />
              <span>
                <T>Discord webhook</T>
              </span>
            </Badge>
            {pushSettings !== null ? (
              <Badge variant={pushSettings.configured ? "success" : "outline"} size="sm">
                <BellIcon />
                <span>
                  {pushSettings.configured ? <T>Push alerts on</T> : <T>Push alerts off</T>}
                </span>
              </Badge>
            ) : null}
            <span className="text-2xs tabular-nums">{formatRelativeTime(overview.checkedAt)}</span>
          </div>
        </div>

        {topRoutes.length > 0 || topCategories.length > 0 ? (
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-border bg-card px-3.5 py-2.5">
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="text-xs font-medium text-muted-foreground">
                <T>Recent hotspots</T>
              </span>
              {topCategories.map(([cat, count]) => (
                <Badge key={cat} variant="secondary" size="sm">
                  <span>{cat}</span>
                  <span className="tabular-nums">{count}</span>
                </Badge>
              ))}
              {topRoutes.map(([routePath, count]) => (
                <Button
                  key={routePath}
                  size="xs"
                  variant="ghost-muted"
                  onClick={() => props.onOpenFeedback()}
                >
                  <span className="max-w-36 truncate font-mono text-2xs">{routePath}</span>
                  <Badge variant="outline" size="sm">
                    {count}
                  </Badge>
                </Button>
              ))}
            </div>
          </div>
        ) : null}

        <section className="rounded-lg border border-border bg-card">
          <div className="flex items-center justify-between border-b border-border/70 px-3.5 py-2.5">
            <div>
              <h3 className="text-sm font-medium text-foreground">
                <T>Recent open feedback</T>
              </h3>
              <p className="text-xs text-muted-foreground">
                <T>Highest-priority reports waiting on review or reply.</T>
              </p>
            </div>
            <Button size="xs" variant="outline" onClick={() => props.onOpenFeedback()}>
              <span>
                <T>Open inbox</T>
              </span>
              <ArrowUpRightIcon />
            </Button>
          </div>
          {overview.recent.length === 0 ? (
            <div className="px-4 py-8 text-center text-xs text-muted-foreground">
              <T>No open feedback reports right now.</T>
            </div>
          ) : (
            <div className="divide-y divide-border/70">
              {overview.recent.map((report) => (
                <button
                  key={report.id}
                  type="button"
                  onClick={() => props.onOpenFeedback(report.id)}
                  className="flex w-full items-start gap-3 px-3.5 py-2.5 text-left transition-colors hover:bg-accent/50"
                >
                  <div className="min-w-0 flex-1">
                    <div className="flex flex-wrap items-center gap-1.5">
                      <Badge variant={statusBadgeVariant(report.status)} size="sm">
                        {report.status.replace("_", " ")}
                      </Badge>
                      <Badge variant={priorityBadgeVariant(report.priority)} size="sm">
                        {report.priority}
                      </Badge>
                      <Badge variant="outline" size="sm">
                        {report.category}
                      </Badge>
                      <span className="text-xs font-medium text-foreground">
                        {report.submitter}
                      </span>
                      <span className="ml-auto text-2xs text-muted-foreground tabular-nums">
                        {formatRelativeTime(report.createdAt)}
                      </span>
                    </div>
                    <p className="mt-1 line-clamp-2 text-xs text-muted-foreground">
                      {report.message}
                    </p>
                  </div>
                </button>
              ))}
            </div>
          )}
        </section>
      </div>
    </div>
  );
}
