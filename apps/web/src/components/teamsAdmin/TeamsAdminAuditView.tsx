import { msg, T, useGT, useMessages } from "gt-react";
import { ChevronDownIcon, ChevronRightIcon, RefreshCwIcon, SearchIcon } from "lucide-react";
import { type FormEvent, useEffect, useState } from "react";

import { Badge } from "~/components/ui/badge";
import { Button } from "~/components/ui/button";
import { Input } from "~/components/ui/input";
import { Spinner } from "~/components/ui/spinner";

import { type AuditHistoryEntry, formatShortDateTime, teamsAdminClient } from "./teamsAdminClient";

interface TeamsAdminAuditViewProps {
  readonly initialTarget?: string | undefined;
  readonly onOpenPlayer?: (accountId: string) => void;
  readonly onOpenFeedback?: (reportId: string) => void;
}

interface AuditFetchState {
  readonly key: string;
  readonly entries: ReadonlyArray<AuditHistoryEntry>;
  readonly hasMore: boolean;
  readonly error: string | null;
}

type AuditCategory =
  | "all"
  | "feedback"
  | "balances"
  | "membership"
  | "moderation"
  | "cards"
  | "rules";

const AUDIT_CATEGORIES = [
  { value: "all" as const, label: msg("All") },
  { value: "feedback" as const, label: msg("Feedback") },
  { value: "balances" as const, label: msg("Balances") },
  { value: "membership" as const, label: msg("Membership") },
  { value: "moderation" as const, label: msg("Moderation") },
  { value: "cards" as const, label: msg("Cards") },
  { value: "rules" as const, label: msg("Rules") },
] as const;

interface DiffRow {
  readonly field: string;
  readonly before: string;
  readonly after: string;
}

function formatDiffScalar(value: unknown): string {
  if (value === undefined) return "none";
  if (value === null) return "null";
  if (typeof value === "string") return value.length > 140 ? `${value.slice(0, 140)}…` : value;
  if (typeof value === "number" || typeof value === "boolean") return String(value);
  const serialized = JSON.stringify(value);
  return serialized.length > 140 ? `${serialized.slice(0, 140)}…` : serialized;
}

function flattenObject(value: unknown, prefix = ""): Record<string, unknown> {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    return prefix ? { [prefix]: value } : { value };
  }
  const out: Record<string, unknown> = {};
  for (const [key, nested] of Object.entries(value as Record<string, unknown>)) {
    const path = prefix ? `${prefix}.${key}` : key;
    if (nested && typeof nested === "object" && !Array.isArray(nested)) {
      Object.assign(out, flattenObject(nested, path));
    } else {
      out[path] = nested;
    }
  }
  return out;
}

function computeAuditDiff(before: unknown, after: unknown): ReadonlyArray<DiffRow> {
  const left = flattenObject(before);
  const right = flattenObject(after);
  const keys = new Set([...Object.keys(left), ...Object.keys(right)]);
  const diffs: Array<DiffRow> = [];
  for (const key of keys) {
    const beforeVal = left[key];
    const afterVal = right[key];
    if (JSON.stringify(beforeVal) === JSON.stringify(afterVal)) continue;
    diffs.push({
      field: key,
      before: formatDiffScalar(beforeVal),
      after: formatDiffScalar(afterVal),
    });
  }
  return diffs;
}

function matchesAuditCategory(entry: AuditHistoryEntry, category: AuditCategory): boolean {
  if (category === "all") return true;
  const action = entry.action.toLowerCase();
  const target = entry.targetType.toLowerCase();
  switch (category) {
    case "feedback":
      return target === "feedback" || action.includes("feedback");
    case "balances":
      return action.includes("balance") || action.includes("coin") || action.includes("gem");
    case "membership":
      return action.includes("member") || action.includes("supporter") || action.includes("plan");
    case "moderation":
      return action.includes("ban") || action.includes("rename") || action.includes("moderat");
    case "cards":
      return action.includes("card") || action.includes("loan") || action.includes("achieve");
    case "rules":
      return target.includes("rule") || action.includes("rule") || action.includes("username");
  }
}

export function TeamsAdminAuditView(props: TeamsAdminAuditViewProps) {
  const gt = useGT();
  const messages = useMessages();
  const [targetInput, setTargetInput] = useState(props.initialTarget ?? "");
  const [appliedTarget, setAppliedTarget] = useState(props.initialTarget ?? "");
  const [categoryFilter, setCategoryFilter] = useState<AuditCategory>("all");
  const [page, setPage] = useState(1);
  const [refreshTick, setRefreshTick] = useState(1);
  const [expandedId, setExpandedId] = useState<string | null>(null);
  const [showRawId, setShowRawId] = useState<string | null>(null);
  const [fetchState, setFetchState] = useState<AuditFetchState>({
    key: "",
    entries: [],
    hasMore: false,
    error: null,
  });

  const requestKey = `${appliedTarget}\0${page}\0${refreshTick}`;

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- fetches paginated audit history when filter, page, or refresh changes
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .listHistory({ target: appliedTarget || undefined, page }, controller.signal)
      .then((response) => {
        setFetchState({
          key: requestKey,
          entries: response.entries,
          hasMore: response.hasMore,
          error: null,
        });
      })
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setFetchState((current) => ({
          key: requestKey,
          entries: current.entries,
          hasMore: current.hasMore,
          error: cause instanceof Error ? cause.message : gt`Could not load audit history.`,
        }));
      });
    return () => controller.abort();
  }, [appliedTarget, page, requestKey, gt]);

  const loading = fetchState.key !== requestKey;
  const { entries, hasMore, error } = fetchState;
  const visibleEntries = entries.filter((entry) => matchesAuditCategory(entry, categoryFilter));

  function handleSearchSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setPage(1);
    setAppliedTarget(targetInput.trim());
  }

  return (
    <div className="flex min-h-0 flex-1 flex-col overflow-hidden">
      <div className="space-y-2 border-b border-border/70 px-4 py-2.5">
        <form onSubmit={handleSearchSubmit} className="flex flex-wrap items-center gap-2">
          <div className="min-w-0 flex-1">
            <Input
              size="sm"
              font="mono"
              placeholder={gt`Filter by target ID (account UUID, report UUID, or rule fragment)`}
              value={targetInput}
              onChange={(event) => setTargetInput(event.target.value)}
            />
          </div>
          <Button type="submit" size="sm" variant="outline">
            <SearchIcon />
            <span>
              <T>Filter</T>
            </span>
          </Button>
          {appliedTarget ? (
            <Button
              size="sm"
              variant="ghost-muted"
              onClick={() => {
                setTargetInput("");
                setAppliedTarget("");
                setPage(1);
              }}
            >
              <T>Clear</T>
            </Button>
          ) : null}
          <Button
            size="icon-xs"
            variant="ghost-muted"
            aria-label={gt`Refresh audit log`}
            onClick={() => setRefreshTick((tick) => tick + 1)}
            disabled={loading}
          >
            <RefreshCwIcon />
          </Button>
        </form>

        <div className="flex flex-wrap items-center gap-1">
          {AUDIT_CATEGORIES.map((category) => (
            <Button
              key={category.value}
              size="xs"
              variant={categoryFilter === category.value ? "secondary" : "ghost-muted"}
              onClick={() => setCategoryFilter(category.value)}
            >
              {messages(category.label)}
            </Button>
          ))}
        </div>
      </div>

      <div className="min-h-0 flex-1 overflow-y-auto scrollbar-gutter-both p-4">
        <div className="mx-auto flex max-w-5xl flex-col gap-3">
          {error ? (
            <div className="rounded-lg border border-destructive/30 bg-destructive/10 px-3 py-2 text-xs text-destructive-foreground">
              {error}
            </div>
          ) : null}

          {loading && entries.length === 0 ? (
            <div className="flex justify-center p-10">
              <Spinner />
            </div>
          ) : visibleEntries.length === 0 ? (
            <div className="rounded-lg border border-border bg-card p-8 text-center text-xs text-muted-foreground">
              <T>No audit entries match this filter.</T>
            </div>
          ) : (
            <div className="divide-y divide-border/70 rounded-lg border border-border bg-card">
              {visibleEntries.map((entry) => {
                const expanded = expandedId === entry.id;
                const showingRaw = showRawId === entry.id;
                const diffRows = expanded ? computeAuditDiff(entry.before, entry.after) : [];
                return (
                  <div key={entry.id} className="px-3.5 py-2.5">
                    <div className="flex flex-wrap items-start justify-between gap-2">
                      <button
                        type="button"
                        onClick={() => setExpandedId(expanded ? null : entry.id)}
                        className="flex min-w-0 flex-1 items-start gap-2 text-left"
                      >
                        <span className="mt-0.5 text-muted-foreground">
                          {expanded ? (
                            <ChevronDownIcon className="size-3.5" />
                          ) : (
                            <ChevronRightIcon className="size-3.5" />
                          )}
                        </span>
                        <div className="min-w-0 flex-1">
                          <div className="flex flex-wrap items-center gap-1.5">
                            <Badge variant="secondary" size="sm">
                              {entry.action}
                            </Badge>
                            <Badge variant="outline" size="sm">
                              {entry.targetType}
                            </Badge>
                            <span className="truncate font-mono text-2xs text-muted-foreground">
                              {entry.targetId}
                            </span>
                          </div>
                          <p className="mt-1 text-xs text-foreground">{entry.reason}</p>
                          <div className="mt-0.5 text-2xs text-muted-foreground">
                            {gt`by ${entry.actor} · ${formatShortDateTime(entry.createdAt)}`}
                          </div>
                        </div>
                      </button>

                      <div className="flex shrink-0 items-center gap-1">
                        {entry.targetType === "account" && props.onOpenPlayer ? (
                          <Button
                            size="xs"
                            variant="ghost-muted"
                            onClick={() => props.onOpenPlayer?.(entry.targetId)}
                          >
                            <T>Player</T>
                          </Button>
                        ) : null}
                        {entry.targetType === "feedback" && props.onOpenFeedback ? (
                          <Button
                            size="xs"
                            variant="ghost-muted"
                            onClick={() => props.onOpenFeedback?.(entry.targetId)}
                          >
                            <T>Report</T>
                          </Button>
                        ) : null}
                      </div>
                    </div>

                    {expanded ? (
                      <div className="mt-2.5 space-y-2 pl-5">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-3xs font-medium uppercase tracking-wider text-muted-foreground">
                            {showingRaw ? (
                              <T>Raw JSON snapshot</T>
                            ) : (
                              gt`${diffRows.length} changed field(s)`
                            )}
                          </span>
                          <Button
                            size="xs"
                            variant="ghost-muted"
                            onClick={() => setShowRawId(showingRaw ? null : entry.id)}
                          >
                            {showingRaw ? <T>Show diff</T> : <T>Raw JSON</T>}
                          </Button>
                        </div>

                        {!showingRaw && diffRows.length > 0 ? (
                          <div className="divide-y divide-border/60 rounded-md border border-border/70 bg-muted/35">
                            {diffRows.map((row) => (
                              <div
                                key={row.field}
                                className="flex flex-wrap items-baseline gap-x-2 gap-y-0.5 px-2.5 py-1.5 font-mono text-2xs"
                              >
                                <span className="font-semibold text-foreground">{row.field}</span>
                                <span className="text-muted-foreground line-through">
                                  {row.before}
                                </span>
                                <span className="text-muted-foreground">-&gt;</span>
                                <span className="text-success-foreground">{row.after}</span>
                              </div>
                            ))}
                          </div>
                        ) : (
                          <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                            <div className="rounded-md border border-border/70 bg-muted/40 p-2">
                              <div className="mb-1 text-3xs font-medium uppercase tracking-wider text-muted-foreground">
                                <T>Before</T>
                              </div>
                              <pre className="max-h-56 overflow-auto font-mono text-2xs leading-relaxed text-foreground">
                                {JSON.stringify(entry.before, null, 2)}
                              </pre>
                            </div>
                            <div className="rounded-md border border-border/70 bg-muted/40 p-2">
                              <div className="mb-1 text-3xs font-medium uppercase tracking-wider text-muted-foreground">
                                <T>After</T>
                              </div>
                              <pre className="max-h-56 overflow-auto font-mono text-2xs leading-relaxed text-foreground">
                                {JSON.stringify(entry.after, null, 2)}
                              </pre>
                            </div>
                          </div>
                        )}
                      </div>
                    ) : null}
                  </div>
                );
              })}
            </div>
          )}

          <div className="flex items-center justify-between pt-1">
            <span className="text-xs text-muted-foreground tabular-nums">{gt`Page ${page}`}</span>
            <div className="flex items-center gap-1.5">
              <Button
                size="xs"
                variant="outline"
                disabled={page <= 1 || loading}
                onClick={() => setPage((current) => Math.max(1, current - 1))}
              >
                <T>Previous</T>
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
      </div>
    </div>
  );
}
