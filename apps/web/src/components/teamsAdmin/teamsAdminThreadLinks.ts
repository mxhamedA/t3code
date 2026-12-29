import { useSyncExternalStore } from "react";

import type { FeedbackReport } from "./teamsAdminClient";
import { parseFeedbackTelemetry } from "./teamsAdminLaunch";
import type { TeamsAdminTab } from "./TeamsAdminWorkspace";

const STORAGE_KEY = "t3code.teams256.threadLinks.v1";
const EMPTY_LINKS: ReadonlyArray<LinkedFeedbackRef> = [];

export interface LinkedFeedbackRef {
  readonly id: string;
  readonly submitter: string;
  readonly category: string;
  readonly message: string;
  readonly path: string | null;
  readonly canNotify: boolean;
}

export interface TeamsAdminNavRequest {
  readonly seq: number;
  readonly tab: TeamsAdminTab;
  readonly reportId?: string | null;
  readonly targetThreadId?: string | null;
}

type ThreadLinkMap = Record<string, ReadonlyArray<LinkedFeedbackRef>>;

let linksCache: ThreadLinkMap | null = null;
const linkListeners = new Set<() => void>();

let navRequest: TeamsAdminNavRequest | null = null;
let navSeq = 0;
const navListeners = new Set<() => void>();

function readLinksFromStorage(): ThreadLinkMap {
  if (typeof window === "undefined") return {};
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) return {};
    const parsed: unknown = JSON.parse(raw);
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) return {};
    const clean: ThreadLinkMap = {};
    for (const [threadId, value] of Object.entries(parsed)) {
      if (!Array.isArray(value)) continue;
      const items: Array<LinkedFeedbackRef> = [];
      for (const entry of value) {
        if (!entry || typeof entry !== "object") continue;
        const record = entry as Record<string, unknown>;
        if (typeof record.id !== "string" || typeof record.submitter !== "string") continue;
        items.push({
          id: record.id,
          submitter: record.submitter,
          category: typeof record.category === "string" ? record.category : "general",
          message: typeof record.message === "string" ? record.message : "",
          path: typeof record.path === "string" ? record.path : null,
          canNotify: record.canNotify === true,
        });
      }
      if (items.length > 0) clean[threadId] = items;
    }
    return clean;
  } catch {
    return {};
  }
}

function getLinkMap(): ThreadLinkMap {
  if (linksCache === null) {
    linksCache = readLinksFromStorage();
  }
  return linksCache;
}

function saveLinkMap(next: ThreadLinkMap) {
  linksCache = next;
  if (typeof window !== "undefined") {
    try {
      window.localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
    } catch {
      // Ignore storage quota errors.
    }
  }
  for (const listener of linkListeners) listener();
}

export function toLinkedFeedbackRef(report: FeedbackReport): LinkedFeedbackRef {
  const cleanMessage = parseFeedbackTelemetry(report.message).cleanMessage;
  return {
    id: report.id,
    submitter: report.submitter,
    category: report.category,
    message: cleanMessage.slice(0, 220),
    path: report.path,
    canNotify: report.canNotify,
  };
}

export function linkFeedbackReportsToThread(
  threadId: string,
  reports: ReadonlyArray<LinkedFeedbackRef>,
) {
  if (!threadId || reports.length === 0) return;
  const current = getLinkMap();
  const existing = current[threadId] ?? [];
  const merged = [...existing];
  for (const item of reports) {
    const idx = merged.findIndex((entry) => entry.id === item.id);
    if (idx >= 0) {
      merged[idx] = item;
    } else {
      merged.push(item);
    }
  }
  saveLinkMap({ ...current, [threadId]: merged });
}

export function unlinkFeedbackFromThread(threadId: string, reportIds?: ReadonlyArray<string>) {
  if (!threadId) return;
  const current = getLinkMap();
  const existing = current[threadId];
  if (!existing || existing.length === 0) return;

  if (!reportIds || reportIds.length === 0) {
    const next = { ...current };
    delete next[threadId];
    saveLinkMap(next);
    return;
  }

  const drop = new Set(reportIds);
  const remaining = existing.filter((entry) => !drop.has(entry.id));
  const next = { ...current };
  if (remaining.length === 0) {
    delete next[threadId];
  } else {
    next[threadId] = remaining;
  }
  saveLinkMap(next);
}

function subscribeLinks(listener: () => void) {
  linkListeners.add(listener);
  return () => {
    linkListeners.delete(listener);
  };
}

export function useLinkedFeedbackForThread(threadId: string): ReadonlyArray<LinkedFeedbackRef> {
  return useSyncExternalStore(
    subscribeLinks,
    () => getLinkMap()[threadId] ?? EMPTY_LINKS,
    () => EMPTY_LINKS,
  );
}

export function requestTeamsAdminNavigation(target: {
  readonly tab: TeamsAdminTab;
  readonly reportId?: string | null;
  readonly targetThreadId?: string | null;
}) {
  navSeq += 1;
  navRequest = {
    seq: navSeq,
    tab: target.tab,
    ...(target.reportId !== undefined ? { reportId: target.reportId } : {}),
    ...(target.targetThreadId !== undefined ? { targetThreadId: target.targetThreadId } : {}),
  };
  for (const listener of navListeners) listener();
}

function subscribeNav(listener: () => void) {
  navListeners.add(listener);
  return () => {
    navListeners.delete(listener);
  };
}

export function useTeamsAdminNavRequest(): TeamsAdminNavRequest | null {
  return useSyncExternalStore(
    subscribeNav,
    () => navRequest,
    () => null,
  );
}
