import type { EnvironmentId } from "@t3tools/contracts/baseSchemas";
import type { ModelSelection } from "@t3tools/contracts/modelSelection";
import {
  findPromptLinkProjects,
  promptLinkSourceControl,
} from "@t3tools/client-runtime/prompt-links";
import type { EnvironmentProject } from "@t3tools/client-runtime/state/shell";
import { useSyncExternalStore } from "react";

import {
  deriveProviderInstanceEntries,
  getDefaultProviderInstanceModel,
} from "~/providerInstances";
import { appAtomRegistry } from "~/rpc/atomRegistry";
import { serverEnvironment } from "~/state/server";

import type { FeedbackReport } from "./teamsAdminClient";

export const DEFAULT_256TEAMS_REPO = "mxhamedA/world-256-knockout";
export const DEFAULT_256TEAMS_REPO_URL = `https://github.com/${DEFAULT_256TEAMS_REPO}`;

export type LaunchProviderPref = "auto" | "codex" | "antigravity";

const LAUNCH_PROVIDER_STORAGE_KEY = "t3code.teams256.launchProvider.v1";

let cachedPref: LaunchProviderPref | null = null;
const prefListeners = new Set<() => void>();

function readPrefFromStorage(): LaunchProviderPref {
  if (typeof window === "undefined") return "auto";
  try {
    const raw = window.localStorage.getItem(LAUNCH_PROVIDER_STORAGE_KEY);
    if (raw === "codex" || raw === "antigravity" || raw === "auto") return raw;
  } catch {
    // Ignore storage read failures.
  }
  return "auto";
}

export function getTeamsAdminLaunchProvider(): LaunchProviderPref {
  if (cachedPref === null) {
    cachedPref = readPrefFromStorage();
  }
  return cachedPref;
}

export function setTeamsAdminLaunchProvider(next: LaunchProviderPref) {
  if (getTeamsAdminLaunchProvider() === next) return;
  cachedPref = next;
  if (typeof window !== "undefined") {
    try {
      window.localStorage.setItem(LAUNCH_PROVIDER_STORAGE_KEY, next);
    } catch {
      // Ignore storage quota errors.
    }
  }
  for (const listener of prefListeners) listener();
}

function subscribePref(listener: () => void) {
  prefListeners.add(listener);
  return () => {
    prefListeners.delete(listener);
  };
}

export function useTeamsAdminLaunchProvider(): LaunchProviderPref {
  return useSyncExternalStore(subscribePref, getTeamsAdminLaunchProvider, () => "auto");
}

export function find256TeamsProject(
  projects: ReadonlyArray<EnvironmentProject>,
): EnvironmentProject | null {
  const repo = promptLinkSourceControl.repository(DEFAULT_256TEAMS_REPO_URL);
  if (repo) {
    const matched = findPromptLinkProjects(projects, repo)[0];
    if (matched) return matched;
  }
  return (
    projects.find((project) => {
      const lower = `${project.title} ${project.workspaceRoot}`.toLowerCase();
      return (
        lower.includes("world-256-knockout") ||
        lower.includes("256 team") ||
        lower.includes("256teams")
      );
    }) ?? null
  );
}

export function resolveLaunchModelSelection(
  environmentId: EnvironmentId,
  pref: LaunchProviderPref,
): ModelSelection | null {
  if (pref === "auto") return null;
  const providers = appAtomRegistry.get(serverEnvironment.providersValueAtom(environmentId));
  if (!providers || providers.length === 0) return null;
  const entries = deriveProviderInstanceEntries(providers);
  const matching = entries.filter(
    (entry) => entry.driverKind === pref && entry.enabled && entry.isAvailable,
  );
  const chosen =
    matching.find((entry) => entry.isDefault && entry.status === "ready") ??
    matching.find((entry) => entry.status === "ready") ??
    matching.find((entry) => entry.isDefault) ??
    matching[0];
  if (!chosen) return null;
  const model = getDefaultProviderInstanceModel(providers, chosen.instanceId);
  return model ? { instanceId: chosen.instanceId, model } : null;
}

export interface ParsedFeedbackTelemetry {
  readonly cleanMessage: string;
  readonly rawTag: string | null;
  readonly deviceKind: "mobile" | "desktop" | null;
  readonly viewport: string | null;
  readonly browser: string | null;
  readonly appHash: string | null;
  readonly contextLabel: string | null;
}

const TELEMETRY_BLOCK_PATTERN =
  /\[([^\]]*(?:details|telemetry|debug|match|career|client)[^\]]*)\]\s*([^\n]+)$/i;

export function parseFeedbackTelemetry(rawMessage: string): ParsedFeedbackTelemetry {
  const match = TELEMETRY_BLOCK_PATTERN.exec(rawMessage.trim());
  if (!match) {
    return {
      cleanMessage: rawMessage,
      rawTag: null,
      deviceKind: null,
      viewport: null,
      browser: null,
      appHash: null,
      contextLabel: null,
    };
  }

  const tail = match[2]?.trim() ?? "";
  const fullMatch = match[0];
  const stripped = rawMessage.slice(0, rawMessage.lastIndexOf(fullMatch)).trim();

  const touchMatch = /\btouch:(\d+)\b/i.exec(tail);
  const touchCount = touchMatch ? Number.parseInt(touchMatch[1] ?? "0", 10) : null;
  const viewportMatch = /\b(\d{3,4}x\d{3,4})\b/i.exec(tail);
  const appMatch = /\b(app-[a-f0-9]{6,12})\b/i.exec(tail);
  const browserMatch = /\b(Chrome\/\d+|Firefox\/\d+|Version\/\d+|Edg\/\d+|Safari\/\d+)\b/i.exec(
    tail,
  );
  const browserRaw = browserMatch?.[1] ?? null;
  const browser = browserRaw?.startsWith("Version/")
    ? browserRaw.replace("Version/", "Safari ")
    : browserRaw;

  const viewport = viewportMatch?.[1] ?? null;
  let deviceKind: "mobile" | "desktop" | null = null;
  if (touchCount !== null) {
    deviceKind = touchCount > 0 ? "mobile" : "desktop";
  } else if (viewport) {
    const width = Number.parseInt(viewport.split("x")[0] ?? "0", 10);
    if (width > 0) deviceKind = width <= 900 ? "mobile" : "desktop";
  }

  // Extract trailing mode/season context after touch:N when present (e.g. `premier-league S1 W4`).
  let contextLabel: string | null = null;
  if (touchMatch) {
    const afterTouch = tail.slice(touchMatch.index + touchMatch[0].length).trim();
    if (afterTouch) {
      contextLabel = afterTouch.slice(0, 48);
    }
  }

  return {
    cleanMessage: stripped || rawMessage,
    rawTag: `${match[1]} · ${tail}`,
    deviceKind,
    viewport,
    browser,
    appHash: appMatch?.[1] ?? null,
    contextLabel,
  };
}

export type FeedbackGameMode =
  | "club_manager"
  | "world_cup"
  | "club_world"
  | "predictor"
  | "match_2d"
  | "data";

export function classifyFeedbackMode(report: FeedbackReport): FeedbackGameMode | null {
  const path = (report.path ?? "").toLowerCase();
  const msg = report.message.toLowerCase();
  if (path.includes("predictor") || msg.includes("predictor") || msg.includes("amenyah")) {
    return "predictor";
  }
  if (path.includes("club-manager") || path.includes("career") || msg.includes("manager career")) {
    return "club_manager";
  }
  if (path.includes("world-cup") || msg.includes("world cup")) {
    return "world_cup";
  }
  if (path.includes("club-world") || msg.includes("club world") || msg.includes("imperialism")) {
    return "club_world";
  }
  if (
    msg.includes("highlight") ||
    msg.includes("2d") ||
    msg.includes("match engine") ||
    msg.includes("substitution") ||
    msg.includes("penalty") ||
    msg.includes("freeze")
  ) {
    return "match_2d";
  }
  if (report.category === "data") {
    return "data";
  }
  return null;
}
