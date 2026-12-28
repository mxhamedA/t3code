import type { ThreadId } from "@t3tools/contracts/baseSchemas";
import { useNavigate } from "@tanstack/react-router";
import { msg, T, useGT, useMessages } from "gt-react";
import { CheckCircle2Icon, ExternalLinkIcon, SendIcon, ShieldCheckIcon, XIcon } from "lucide-react";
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
  const [resolution, setResolution] = useState<FeedbackResolutionType>("fixed");
  const [notify, setNotify] = useState(true);
  const [replyText, setReplyText] = useState(
    () => "Thanks for reporting. This is fixed in the latest update. Refresh 256teams to grab it.",
  );
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  if (linked.length === 0) return null;

  const first = linked[0]!;
  const notifiableCount = linked.filter((item) => item.canNotify).length;

  function handleOpenInAdmin() {
    requestTeamsAdminNavigation({ tab: "feedback", reportId: first.id });
    void navigate({ to: "/pull-requests", search: { involvement: "all", state: "open" } });
  }

  async function handleResolveLinked(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const shouldNotifyAny = notify && notifiableCount > 0;
    if (shouldNotifyAny && replyText.trim().length < 3) {
      setError(gt`Write a reply of at least 3 characters (or turn off notify).`);
      return;
    }

    setBusy(true);
    setError(null);
    const resolvedIds: Array<string> = [];
    let notifiedCount = 0;
    let failedCount = 0;

    for (const item of linked) {
      try {
        const { report } = await teamsAdminClient.getFeedback(item.id);
        const notifyThis = notify && report.canNotify;
        await teamsAdminClient.updateFeedback(report.id, {
          status: "done",
          priority: report.priority,
          internalNote: report.internalNote,
          notify: notifyThis,
          ...(notifyThis ? { resolutionType: resolution, message: replyText.trim() } : {}),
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
            ? gt`Marked done and queued reply notification for ${notifiedCount} player(s).`
            : gt`Marked done in 256teams Admin.`,
      });
    }

    if (failedCount > 0) {
      setError(gt`${failedCount} report(s) could not be updated. Check 256teams Admin.`);
    } else {
      setReplyOpen(false);
    }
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
            {first.path && linked.length === 1 ? (
              <Badge variant="outline" size="sm">
                {first.path}
              </Badge>
            ) : null}
          </span>
        </AlertTitle>
        <AlertDescription>
          <div className="flex flex-col gap-2">
            <p className="line-clamp-2 text-xs text-muted-foreground">
              {linked.length === 1
                ? first.message
                : linked.map((item) => item.submitter).join(", ")}
            </p>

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
                  <T>Mark fixed & reply</T>
                </span>
              </Button>
              <Button size="xs" variant="outline" onClick={handleOpenInAdmin}>
                <ExternalLinkIcon />
                <span>
                  <T>Open in Admin</T>
                </span>
              </Button>
            </div>

            {replyOpen ? (
              <form
                onSubmit={(event) => void handleResolveLinked(event)}
                className="mt-1 space-y-2 rounded-md border border-border/70 bg-background/80 p-2.5"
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
                        ? gt`Notify (${notifiableCount})`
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
                      placeholder={gt`Reply sent to player(s) in-app`}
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
                  <Button type="submit" size="xs" variant="default" disabled={busy}>
                    {busy ? <Spinner /> : <SendIcon />}
                    <span>
                      {notify && notifiableCount > 0 ? <T>Resolve & notify</T> : <T>Mark done</T>}
                    </span>
                  </Button>
                </div>
              </form>
            ) : null}
          </div>
        </AlertDescription>
        <AlertAction>
          <Button
            aria-label={gt`Unlink feedback report from thread`}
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
