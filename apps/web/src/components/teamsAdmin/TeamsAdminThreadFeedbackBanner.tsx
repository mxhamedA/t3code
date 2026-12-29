import type { ThreadId } from "@t3tools/contracts/baseSchemas";
import { useNavigate } from "@tanstack/react-router";
import { msg, T, useGT, useMessages } from "gt-react";
import {
  CheckCircle2Icon,
  CheckSquareIcon,
  ChevronDownIcon,
  ChevronUpIcon,
  ExternalLinkIcon,
  PlusIcon,
  SendIcon,
  ShieldCheckIcon,
  SquareIcon,
  XIcon,
} from "lucide-react";
import { type FormEvent, useState } from "react";

import { Alert, AlertAction, AlertDescription, AlertTitle } from "~/components/ui/alert";
import { Badge } from "~/components/ui/badge";
import { Button } from "~/components/ui/button";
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

import { publishTeamsAdminOpenCount } from "./teamsAdminBadge";
import { type FeedbackResolutionType, newCommandId, teamsAdminClient } from "./teamsAdminClient";
import {
  requestTeamsAdminNavigation,
  unlinkFeedbackFromThread,
  useLinkedFeedbackForThread,
} from "./teamsAdminThreadLinks";

const THREAD_QUICK_REPLIES = [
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
] as const;

export function TeamsAdminThreadFeedbackBanner({ threadId }: { readonly threadId: ThreadId }) {
  const gt = useGT();
  const messages = useMessages();
  const navigate = useNavigate();
  const linked = useLinkedFeedbackForThread(threadId);

  const [replyOpen, setReplyOpen] = useState(false);
  const [listOpen, setListOpen] = useState(false);
  const [excludedIds, setExcludedIds] = useState<ReadonlyArray<string>>([]);
  const [resolution, setResolution] = useState<FeedbackResolutionType>("fixed");
  const [notify, setNotify] = useState(true);
  const [replyText, setReplyText] = useState(
    () => "Thanks for reporting. This is fixed in the latest update. Refresh 256teams to grab it.",
  );
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  if (linked.length === 0) return null;

  const first = linked[0]!;
  const excludedSet = new Set(excludedIds);
  const activeTargets = linked.filter((item) => !excludedSet.has(item.id));
  const notifiableCount = activeTargets.filter((item) => item.canNotify).length;
  const totalNotifiable = linked.filter((item) => item.canNotify).length;

  function toggleTarget(reportId: string) {
    setExcludedIds((current) =>
      current.includes(reportId) ? current.filter((id) => id !== reportId) : [...current, reportId],
    );
  }

  function handleOpenInAdmin(reportId?: string) {
    requestTeamsAdminNavigation({ tab: "feedback", reportId: reportId ?? first.id });
    void navigate({ to: "/pull-requests", search: { involvement: "all", state: "open" } });
  }

  function handleAddMoreFeedback() {
    requestTeamsAdminNavigation({ tab: "feedback", reportId: null, targetThreadId: threadId });
    void navigate({ to: "/pull-requests", search: { involvement: "all", state: "open" } });
  }

  async function resolveReports(
    targets: typeof linked,
    shouldNotify: boolean,
    targetResolution: FeedbackResolutionType,
    messageText: string,
  ) {
    if (targets.length === 0) {
      setError(gt`Select at least 1 report to mark fixed.`);
      return;
    }
    const targetNotifiable = targets.filter((item) => item.canNotify).length;
    const willNotifyAny = shouldNotify && targetNotifiable > 0;
    if (willNotifyAny && messageText.trim().length < 3) {
      setError(gt`Write a reply of at least 3 characters (or turn off notify).`);
      return;
    }

    setBusy(true);
    setError(null);
    const resolvedIds: Array<string> = [];
    let notifiedCount = 0;
    let failedCount = 0;

    for (const item of targets) {
      try {
        const { report } = await teamsAdminClient.getFeedback(item.id);
        const notifyThis = shouldNotify && report.canNotify;
        await teamsAdminClient.updateFeedback(report.id, {
          status: "done",
          priority: report.priority,
          internalNote: report.internalNote,
          notify: notifyThis,
          ...(notifyThis ? { resolutionType: targetResolution, message: messageText.trim() } : {}),
          version: report.version,
          commandId: newCommandId(),
          reason: `Resolved from linked T3 thread ${threadId}`,
        });
        resolvedIds.push(item.id);
        if (notifyThis) notifiedCount += 1;
      } catch {
        failedCount += 1;
      }
    }

    setBusy(false);

    if (resolvedIds.length > 0) {
      unlinkFeedbackFromThread(threadId, resolvedIds);
      setExcludedIds((current) => current.filter((id) => !resolvedIds.includes(id)));
      void teamsAdminClient
        .getOverview()
        .then((overview) => {
          const open =
            (overview.feedback.new ?? 0) +
            (overview.feedback.in_progress ?? 0) +
            (overview.feedback.on_hold ?? 0);
          publishTeamsAdminOpenCount(open);
        })
        .catch(() => undefined);

      toastManager.add({
        type: "success",
        title:
          resolvedIds.length === 1
            ? gt`Resolved feedback report`
            : gt`Resolved ${resolvedIds.length} feedback reports`,
        description:
          notifiedCount > 0
            ? gt`Marked fixed and notified ${notifiedCount} player(s) in-app.`
            : gt`Marked done in 256teams Admin.`,
      });
    }

    if (failedCount > 0) {
      setError(gt`${failedCount} report(s) could not be updated. Check 256teams Admin.`);
    } else {
      setReplyOpen(false);
    }
  }

  function handleResolveLinked(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    void resolveReports(activeTargets, notify, resolution, replyText);
  }

  return (
    <div className="pointer-events-auto mx-auto w-fit max-w-[calc(100%-2rem)] pt-3">
      <Alert variant="info" role="status" surface="glass" controlAlignment="first-line">
        <ShieldCheckIcon />
        <AlertTitle>
          <span className="inline-flex flex-wrap items-center gap-1.5">
            <span>
              {linked.length === 1
                ? gt`Linked to ${first.submitter}'s ${first.category} report`
                : gt`Linked to ${linked.length} 256teams feedback reports`}
            </span>
            {linked.length > 1 && totalNotifiable > 0 ? (
              <Badge variant="secondary" size="sm">
                {gt`${totalNotifiable} can notify`}
              </Badge>
            ) : null}
            {first.path && linked.length === 1 ? (
              <Badge variant="outline" size="sm">
                {first.path}
              </Badge>
            ) : null}
          </span>
        </AlertTitle>
        <AlertDescription>
          <div className="flex flex-col gap-2">
            {linked.length === 1 ? (
              <p className="line-clamp-2 text-xs text-muted-foreground">{first.message}</p>
            ) : !listOpen && !replyOpen ? (
              <p className="line-clamp-1 text-xs text-muted-foreground">
                {linked
                  .map((item) => (item.path ? `${item.submitter} (${item.path})` : item.submitter))
                  .join(" · ")}
              </p>
            ) : null}

            <div className="flex flex-wrap items-center gap-1.5">
              <Button
                size="xs"
                variant={replyOpen ? "secondary" : "default"}
                onClick={() => {
                  setReplyOpen((open) => !open);
                  setError(null);
                }}
              >
                <CheckCircle2Icon />
                <span>
                  {linked.length === 1 ? (
                    <T>Mark fixed & notify</T>
                  ) : (
                    gt`Notify all fixed (${linked.length})`
                  )}
                </span>
              </Button>
              {linked.length > 1 ? (
                <Button
                  size="xs"
                  variant={listOpen ? "secondary" : "outline"}
                  onClick={() => setListOpen((open) => !open)}
                >
                  {listOpen ? <ChevronUpIcon /> : <ChevronDownIcon />}
                  <span>{gt`Reports (${linked.length})`}</span>
                </Button>
              ) : null}
              <Button size="xs" variant="outline" onClick={handleAddMoreFeedback}>
                <PlusIcon />
                <span>
                  <T>Add more</T>
                </span>
              </Button>
              <Button size="xs" variant="ghost-muted" onClick={() => handleOpenInAdmin()}>
                <ExternalLinkIcon />
                <span>
                  <T>Admin</T>
                </span>
              </Button>
            </div>

            {linked.length > 1 && (listOpen || replyOpen) ? (
              <div className="max-h-44 divide-y divide-border/60 overflow-y-auto overscroll-contain rounded-md border border-border/70 bg-background/70">
                {linked.map((item) => {
                  const selected = !excludedSet.has(item.id);
                  return (
                    <div
                      key={item.id}
                      className="flex items-start justify-between gap-2 px-2.5 py-1.5 text-xs"
                    >
                      <button
                        type="button"
                        onClick={() => toggleTarget(item.id)}
                        className="flex min-w-0 flex-1 items-start gap-2 text-left"
                      >
                        <span className="mt-0.5 shrink-0 text-muted-foreground">
                          {selected ? (
                            <CheckSquareIcon className="size-3.5 text-foreground" />
                          ) : (
                            <SquareIcon className="size-3.5 opacity-60" />
                          )}
                        </span>
                        <span className="min-w-0 flex-1">
                          <span className="flex flex-wrap items-center gap-1">
                            <span className="font-medium text-foreground">{item.submitter}</span>
                            <Badge variant="outline" size="sm">
                              {item.category}
                            </Badge>
                            {item.path ? (
                              <span className="font-mono text-2xs text-muted-foreground">
                                {item.path}
                              </span>
                            ) : null}
                            {!item.canNotify ? (
                              <span className="text-2xs text-muted-foreground">
                                <T>(no return address)</T>
                              </span>
                            ) : null}
                          </span>
                          <span className="mt-0.5 line-clamp-1 block text-2xs text-muted-foreground">
                            {item.message}
                          </span>
                        </span>
                      </button>
                      <div className="flex shrink-0 items-center gap-0.5">
                        <Button
                          size="icon-xs"
                          variant="ghost-muted"
                          aria-label={gt`Inspect report in Admin`}
                          onClick={() => handleOpenInAdmin(item.id)}
                        >
                          <ExternalLinkIcon />
                        </Button>
                        <Button
                          size="icon-xs"
                          variant="ghost-muted"
                          aria-label={gt`Unlink this report`}
                          onClick={() => unlinkFeedbackFromThread(threadId, [item.id])}
                        >
                          <XIcon />
                        </Button>
                      </div>
                    </div>
                  );
                })}
              </div>
            ) : null}

            {replyOpen ? (
              <form
                onSubmit={handleResolveLinked}
                className="mt-0.5 space-y-2 rounded-md border border-border/70 bg-background/80 p-2.5"
              >
                <div className="flex flex-wrap items-center justify-between gap-1.5">
                  <div className="flex flex-wrap items-center gap-1">
                    {THREAD_QUICK_REPLIES.map((template) => (
                      <Button
                        key={template.id}
                        size="xs"
                        variant="ghost-muted"
                        onClick={() => {
                          setResolution(template.resolution);
                          setReplyText(messages(template.text));
                        }}
                      >
                        {messages(template.label)}
                      </Button>
                    ))}
                  </div>
                  <div className="flex items-center gap-1.5">
                    <span className="text-2xs text-muted-foreground">
                      {notifiableCount > 0
                        ? gt`Notify ${notifiableCount} of ${activeTargets.length}`
                        : gt`No return address`}
                    </span>
                    <Switch
                      size="sm"
                      checked={notify && notifiableCount > 0}
                      disabled={notifiableCount === 0}
                      onCheckedChange={setNotify}
                    />
                  </div>
                </div>

                {notify && notifiableCount > 0 ? (
                  <div className="space-y-2">
                    <div className="w-32">
                      <Select
                        value={resolution}
                        onValueChange={(value) => {
                          if (value) setResolution(value as FeedbackResolutionType);
                        }}
                      >
                        <SelectTrigger size="compact">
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
                    <Textarea
                      size="sm"
                      rows={2}
                      value={replyText}
                      onChange={(event) => setReplyText(event.target.value)}
                      placeholder={gt`Reply sent to all checked player(s) in-app`}
                    />
                  </div>
                ) : null}

                {error ? <p className="text-2xs text-destructive-foreground">{error}</p> : null}

                <div className="flex justify-end gap-1.5">
                  <Button
                    size="xs"
                    variant="ghost-muted"
                    disabled={busy}
                    onClick={() => setReplyOpen(false)}
                  >
                    <T>Cancel</T>
                  </Button>
                  <Button
                    type="submit"
                    size="xs"
                    variant="default"
                    disabled={busy || activeTargets.length === 0}
                  >
                    {busy ? <Spinner /> : <SendIcon />}
                    <span>
                      {notify && notifiableCount > 0
                        ? gt`Notify & mark fixed (${activeTargets.length})`
                        : gt`Mark fixed (${activeTargets.length})`}
                    </span>
                  </Button>
                </div>
              </form>
            ) : null}
          </div>
        </AlertDescription>
        <AlertAction>
          <Button
            aria-label={gt`Unlink all feedback reports from thread`}
            onClick={() => unlinkFeedbackFromThread(threadId)}
            size="icon-xs"
            variant="ghost-muted"
          >
            <XIcon />
          </Button>
        </AlertAction>
      </Alert>
    </div>
  );
}
