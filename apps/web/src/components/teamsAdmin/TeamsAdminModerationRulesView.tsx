import { T, useGT } from "gt-react";
import { BanIcon, CheckCircle2Icon, PlusIcon, RefreshCwIcon, ShieldAlertIcon } from "lucide-react";
import { type FormEvent, useEffect, useState } from "react";

import { Badge } from "~/components/ui/badge";
import { Button } from "~/components/ui/button";
import { Input } from "~/components/ui/input";
import { Spinner } from "~/components/ui/spinner";

import {
  formatShortDateTime,
  newCommandId,
  teamsAdminClient,
  type UsernameRuleItem,
} from "./teamsAdminClient";

interface RulesFetchState {
  readonly tick: number;
  readonly rules: ReadonlyArray<UsernameRuleItem>;
  readonly error: string | null;
}

export function TeamsAdminModerationRulesView() {
  const gt = useGT();
  const [refreshTick, setRefreshTick] = useState(1);
  const [fetchState, setFetchState] = useState<RulesFetchState>({
    tick: 0,
    rules: [],
    error: null,
  });
  const [fragment, setFragment] = useState("");
  const [reason, setReason] = useState("");
  const [submitting, setSubmitting] = useState<string | null>(null);
  const [actionError, setActionError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- fetches username rules on mount and manual refresh
  useEffect(() => {
    const controller = new AbortController();
    void teamsAdminClient
      .listUsernameRules(controller.signal)
      .then((response) => {
        setFetchState({ tick: refreshTick, rules: response.rules, error: null });
      })
      .catch((cause) => {
        if (controller.signal.aborted) return;
        setFetchState((current) => ({
          tick: refreshTick,
          rules: current.rules,
          error: cause instanceof Error ? cause.message : gt`Could not load username rules.`,
        }));
      });
    return () => controller.abort();
  }, [refreshTick, gt]);

  const loading = fetchState.tick !== refreshTick;
  const rules = fetchState.rules;
  const error = actionError ?? fetchState.error;

  async function handleBlockFragment(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const cleaned = fragment.trim().toLowerCase();
    const trimmedReason = reason.trim();
    if (!cleaned) {
      setActionError(gt`Enter 1-20 letters, numbers, or underscores.`);
      return;
    }
    if (trimmedReason.length < 3) {
      setActionError(gt`Add an audit reason (at least 3 characters).`);
      return;
    }
    const existing = rules.find((rule) => rule.fragment === cleaned);
    setSubmitting("new");
    setActionError(null);
    setNotice(null);
    try {
      const response = await teamsAdminClient.adjustUsernameRule({
        operation: "block",
        fragment: cleaned,
        expectedVersion: existing?.version ?? 0,
        commandId: newCommandId(),
        reason: trimmedReason,
      });
      setFetchState({ tick: refreshTick, rules: response.rules, error: null });
      setFragment("");
      setReason("");
      setNotice(gt`Blocked username fragment "${cleaned}".`);
    } catch (cause) {
      setActionError(
        cause instanceof Error ? cause.message : gt`Could not block username fragment.`,
      );
    }
    setSubmitting(null);
  }

  async function handleToggleRule(rule: UsernameRuleItem) {
    const operation = rule.active ? "unblock" : "block";
    const auditReason =
      reason.trim().length >= 3
        ? reason.trim()
        : rule.active
          ? `Unblock username fragment ${rule.fragment}`
          : `Re-block username fragment ${rule.fragment}`;
    setSubmitting(rule.id);
    setActionError(null);
    setNotice(null);
    try {
      const response = await teamsAdminClient.adjustUsernameRule({
        operation,
        fragment: rule.fragment,
        expectedVersion: rule.version,
        commandId: newCommandId(),
        reason: auditReason,
      });
      setFetchState({ tick: refreshTick, rules: response.rules, error: null });
      setNotice(
        operation === "block" ? gt`Blocked "${rule.fragment}".` : gt`Unblocked "${rule.fragment}".`,
      );
    } catch (cause) {
      setActionError(cause instanceof Error ? cause.message : gt`Could not update username rule.`);
    }
    setSubmitting(null);
  }

  const activeCount = rules.filter((rule) => rule.active).length;

  return (
    <div className="min-h-0 flex-1 overflow-y-auto scrollbar-gutter-both p-4">
      <div className="mx-auto flex max-w-4xl flex-col gap-4">
        <form
          onSubmit={(event) => void handleBlockFragment(event)}
          className="rounded-lg border border-border bg-card p-3.5"
        >
          <div className="flex items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-medium text-foreground">
                <T>Blocked username fragments</T>
              </h3>
              <p className="text-xs text-muted-foreground">
                <T>
                  Accounts matching an active fragment are flagged for mandatory rename; new signups
                  cannot use it.
                </T>
              </p>
            </div>
            <Button
              size="icon-xs"
              variant="ghost-muted"
              aria-label={gt`Refresh rules`}
              onClick={() => setRefreshTick((tick) => tick + 1)}
              disabled={loading}
            >
              <RefreshCwIcon />
            </Button>
          </div>

          <div className="mt-3 grid grid-cols-1 gap-2 sm:grid-cols-[1fr_1.4fr_auto]">
            <Input
              size="sm"
              font="mono"
              placeholder={gt`fragment (a-z, 0-9, _)`}
              value={fragment}
              onChange={(event) => setFragment(event.target.value)}
              disabled={submitting !== null}
            />
            <Input
              size="sm"
              placeholder={gt`Audit reason (min 3 chars)`}
              value={reason}
              onChange={(event) => setReason(event.target.value)}
              disabled={submitting !== null}
            />
            <Button type="submit" size="sm" variant="default" disabled={submitting !== null}>
              {submitting === "new" ? <Spinner /> : <PlusIcon />}
              <span>
                <T>Block</T>
              </span>
            </Button>
          </div>

          {error ? <p className="mt-2.5 text-xs text-destructive-foreground">{error}</p> : null}
          {notice ? <p className="mt-2.5 text-xs text-success-foreground">{notice}</p> : null}
        </form>

        <section className="rounded-lg border border-border bg-card">
          <div className="flex items-center justify-between border-b border-border/70 px-3.5 py-2.5">
            <div className="flex items-center gap-2 text-xs font-medium text-foreground">
              <ShieldAlertIcon className="size-3.5 text-muted-foreground" />
              <span>
                <T>Configured rules</T>
              </span>
              <Badge variant="secondary" size="sm">
                {activeCount} / {rules.length}
              </Badge>
            </div>
          </div>

          {loading && rules.length === 0 ? (
            <div className="flex justify-center p-8">
              <Spinner />
            </div>
          ) : rules.length === 0 ? (
            <div className="p-8 text-center text-xs text-muted-foreground">
              <T>No blocked username fragments yet.</T>
            </div>
          ) : (
            <div className="divide-y divide-border/70">
              {rules.map((rule) => (
                <div
                  key={rule.id}
                  className="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2.5"
                >
                  <div className="min-w-0 flex-1">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="font-mono text-xs font-medium text-foreground">
                        {rule.fragment}
                      </span>
                      <Badge variant={rule.active ? "error" : "outline"} size="sm">
                        {rule.active ? <T>Active</T> : <T>Inactive</T>}
                      </Badge>
                      <Badge variant="secondary" size="sm">
                        {gt`${rule.matchingAccounts} matching`}
                      </Badge>
                    </div>
                    <div className="mt-0.5 text-2xs text-muted-foreground">
                      {gt`v${rule.version} · updated ${formatShortDateTime(rule.updatedAt)}`}
                    </div>
                  </div>
                  <Button
                    size="xs"
                    variant={rule.active ? "outline" : "destructive-outline"}
                    disabled={submitting !== null}
                    onClick={() => void handleToggleRule(rule)}
                  >
                    {submitting === rule.id ? (
                      <Spinner />
                    ) : rule.active ? (
                      <CheckCircle2Icon />
                    ) : (
                      <BanIcon />
                    )}
                    <span>{rule.active ? <T>Unblock</T> : <T>Block</T>}</span>
                  </Button>
                </div>
              ))}
            </div>
          )}
        </section>
      </div>
    </div>
  );
}
