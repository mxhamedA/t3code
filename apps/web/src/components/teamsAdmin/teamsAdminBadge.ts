import { useSyncExternalStore } from "react";

import { teamsAdminClient } from "./teamsAdminClient";

const POLL_INTERVAL_MS = 60_000;

let openFeedbackCount: number | null = null;
let pollTimer: number | null = null;
let inflight = false;
const listeners = new Set<() => void>();

function notify() {
  for (const listener of listeners) listener();
}

export function publishTeamsAdminOpenCount(count: number | null) {
  if (openFeedbackCount === count) return;
  openFeedbackCount = count;
  notify();
}

async function pollOverviewCount() {
  if (inflight) return;
  if (typeof document !== "undefined" && document.visibilityState === "hidden") return;
  inflight = true;
  try {
    const overview = await teamsAdminClient.getOverview();
    const open =
      (overview.feedback.new ?? 0) +
      (overview.feedback.in_progress ?? 0) +
      (overview.feedback.on_hold ?? 0);
    publishTeamsAdminOpenCount(open);
  } catch {
    // Unauthenticated or bridge offline: stay quiet so the sidebar never shows errors.
  }
  inflight = false;
}

function handleVisibilityChange() {
  if (typeof document !== "undefined" && document.visibilityState === "visible") {
    void pollOverviewCount();
  }
}

function ensurePollingStarted() {
  if (typeof window === "undefined" || pollTimer !== null) return;
  void pollOverviewCount();
  pollTimer = window.setInterval(() => {
    void pollOverviewCount();
  }, POLL_INTERVAL_MS);
  document.addEventListener("visibilitychange", handleVisibilityChange);
}

function stopPollingIfUnused() {
  if (listeners.size > 0 || pollTimer === null || typeof window === "undefined") return;
  window.clearInterval(pollTimer);
  pollTimer = null;
  document.removeEventListener("visibilitychange", handleVisibilityChange);
}

function subscribe(listener: () => void) {
  listeners.add(listener);
  ensurePollingStarted();
  return () => {
    listeners.delete(listener);
    stopPollingIfUnused();
  };
}

function getSnapshot(): number {
  return openFeedbackCount ?? 0;
}

export function useTeamsAdminOpenCount(): number {
  return useSyncExternalStore(subscribe, getSnapshot, () => 0);
}
