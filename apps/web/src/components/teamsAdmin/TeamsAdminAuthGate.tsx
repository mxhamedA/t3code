import { T, useGT } from "gt-react";
import {
  ExternalLinkIcon,
  GlobeIcon,
  KeyRoundIcon,
  RotateCcwIcon,
  ShieldCheckIcon,
} from "lucide-react";
import { type FormEvent, useState } from "react";

import { Button } from "~/components/ui/button";
import { Input } from "~/components/ui/input";
import { Spinner } from "~/components/ui/spinner";

import { type TeamsAdminAuthStatus, teamsAdminClient } from "./teamsAdminClient";

interface TeamsAdminAuthGateProps {
  readonly baseUrl: string;
  readonly initialError?: string | undefined;
  readonly compact?: boolean;
  readonly onAuthenticated: (status: TeamsAdminAuthStatus) => void;
}

export function TeamsAdminAuthGate(props: TeamsAdminAuthGateProps) {
  const gt = useGT();
  const [identifier, setIdentifier] = useState("");
  const [password, setPassword] = useState("");
  const [sessionToken, setSessionToken] = useState("");
  const [showTokenForm, setShowTokenForm] = useState(false);
  const [busy, setBusy] = useState<"password" | "oauth" | "token" | null>(null);
  const [error, setError] = useState<string | null>(props.initialError ?? null);

  const hasDesktopOAuth =
    typeof window !== "undefined" && typeof window.desktopBridge?.signInTeamsAdmin === "function";
  const restoreBundledFrontend =
    typeof window !== "undefined" && window.desktopBridge?.isCustomFrontend?.() === true
      ? window.desktopBridge.restoreBundledFrontend
      : undefined;

  function openExternalAdmin() {
    const url = `${props.baseUrl}/admin`;
    if (window.desktopBridge?.openExternal) {
      void window.desktopBridge.openExternal(url);
      return;
    }
    window.open(url, "_blank", "noopener,noreferrer");
  }

  async function handlePasswordSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!identifier.trim() || !password) {
      setError(gt`Enter your owner email or username and password.`);
      return;
    }
    setBusy("password");
    setError(null);
    try {
      const status = await teamsAdminClient.loginWithPassword({
        identifier: identifier.trim(),
        password,
        baseUrl: props.baseUrl,
      });
      setPassword("");
      props.onAuthenticated(status);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : gt`Could not sign in to 256teams.`);
    }
    setBusy(null);
  }

  async function handleDesktopOAuth() {
    const signIn = window.desktopBridge?.signInTeamsAdmin;
    if (!signIn) return;
    setBusy("oauth");
    setError(null);
    try {
      const token = await signIn(props.baseUrl);
      if (token) {
        const status = await teamsAdminClient.saveSessionToken({
          token,
          baseUrl: props.baseUrl,
        });
        props.onAuthenticated(status);
      }
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : gt`Could not verify 256teams session.`);
    }
    setBusy(null);
  }

  async function handleTokenSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!sessionToken.trim()) {
      setError(gt`Paste your 256teams session cookie value.`);
      return;
    }
    setBusy("token");
    setError(null);
    try {
      const status = await teamsAdminClient.saveSessionToken({
        token: sessionToken.trim(),
        baseUrl: props.baseUrl,
      });
      setSessionToken("");
      props.onAuthenticated(status);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : gt`Invalid 256teams owner session.`);
    }
    setBusy(null);
  }

  return (
    <div className="flex h-full min-h-0 flex-1 items-center justify-center overflow-y-auto scrollbar-gutter-both p-4 sm:p-6">
      <div
        className={
          props.compact
            ? "w-full max-w-sm rounded-xl border border-border bg-card p-5 shadow-xs"
            : "w-full max-w-md rounded-xl border border-border bg-card p-6 shadow-xs"
        }
      >
        <div className="flex items-start gap-3">
          <div className="flex size-9 shrink-0 items-center justify-center rounded-lg border border-border bg-muted/60 text-foreground">
            <ShieldCheckIcon className="size-4.5" />
          </div>
          <div className="min-w-0 flex-1">
            <h2 className="text-base font-semibold tracking-tight text-foreground">
              <T>Connect 256teams Admin</T>
            </h2>
            <p className="mt-1 text-xs leading-relaxed text-muted-foreground">
              <T>
                Sign in with your 256teams owner account to manage feedback reports, players,
                moderation rules, and audit logs natively inside T3 Code.
              </T>
            </p>
          </div>
        </div>

        <div className="mt-3 flex items-center gap-1.5 rounded-md border border-border/70 bg-muted/40 px-2.5 py-1.5 text-xs text-muted-foreground">
          <GlobeIcon className="size-3.5 shrink-0" />
          <span className="truncate font-mono">{props.baseUrl}</span>
        </div>

        {error ? (
          <div className="mt-3 rounded-lg border border-destructive/30 bg-destructive/10 px-3 py-2 text-xs text-destructive-foreground">
            {error}
          </div>
        ) : null}

        {hasDesktopOAuth ? (
          <div className="mt-4 space-y-3">
            <div className="flex flex-col">
              <Button
                variant="default"
                size="default"
                disabled={busy !== null}
                onClick={() => void handleDesktopOAuth()}
              >
                {busy === "oauth" ? <Spinner /> : <ShieldCheckIcon />}
                <span>
                  <T>Sign in with Google / Discord</T>
                </span>
              </Button>
            </div>
            <div className="flex items-center gap-2 text-2xs text-muted-foreground">
              <div className="h-px flex-1 bg-border" />
              <span>
                <T>or password</T>
              </span>
              <div className="h-px flex-1 bg-border" />
            </div>
          </div>
        ) : null}

        <form className="mt-4 space-y-3" onSubmit={(event) => void handlePasswordSubmit(event)}>
          <div className="space-y-1">
            <label
              htmlFor="teams-admin-identifier"
              className="text-xs font-medium text-muted-foreground"
            >
              <T>Owner email or username</T>
            </label>
            <Input
              id="teams-admin-identifier"
              type="text"
              autoComplete="username"
              placeholder={gt`you@example.com`}
              value={identifier}
              onChange={(event) => setIdentifier(event.target.value)}
              disabled={busy !== null}
            />
          </div>
          <div className="space-y-1">
            <label
              htmlFor="teams-admin-password"
              className="text-xs font-medium text-muted-foreground"
            >
              <T>Password</T>
            </label>
            <Input
              id="teams-admin-password"
              type="password"
              autoComplete="current-password"
              placeholder={gt`Password`}
              value={password}
              onChange={(event) => setPassword(event.target.value)}
              disabled={busy !== null}
            />
          </div>
          <div className="flex flex-col pt-1">
            <Button
              type="submit"
              variant={hasDesktopOAuth ? "outline" : "default"}
              disabled={busy !== null}
            >
              {busy === "password" ? <Spinner /> : null}
              <span>
                <T>Sign in</T>
              </span>
            </Button>
          </div>
        </form>

        <div className="mt-4 border-t border-border/70 pt-3">
          <Button
            variant="ghost-muted"
            size="xs"
            onClick={() => setShowTokenForm((current) => !current)}
          >
            <KeyRoundIcon />
            <span>
              {showTokenForm ? (
                <T>Hide session token option</T>
              ) : (
                <T>Signed in via Google/Discord on the web? Paste session cookie</T>
              )}
            </span>
          </Button>

          {showTokenForm ? (
            <form className="mt-3 space-y-2.5" onSubmit={(event) => void handleTokenSubmit(event)}>
              <p className="text-2xs leading-relaxed text-muted-foreground">
                <T>
                  Copy the value of the __Host-world256_session cookie from www.256teams.com in
                  DevTools. Stored locally with 0600 permissions inside this fork&apos;s home
                  directory.
                </T>
              </p>
              <Input
                type="password"
                font="mono"
                size="sm"
                placeholder={gt`43-character session token`}
                value={sessionToken}
                onChange={(event) => setSessionToken(event.target.value)}
                disabled={busy !== null}
              />
              <div className="flex flex-wrap items-center justify-between gap-2">
                <Button type="button" size="xs" variant="ghost-muted" onClick={openExternalAdmin}>
                  <ExternalLinkIcon />
                  <span>
                    <T>Open 256teams.com/admin</T>
                  </span>
                </Button>
                <Button type="submit" size="sm" variant="secondary" disabled={busy !== null}>
                  {busy === "token" ? <Spinner /> : null}
                  <span>
                    <T>Verify and connect</T>
                  </span>
                </Button>
              </div>
            </form>
          ) : null}
        </div>

        {restoreBundledFrontend ? (
          <div className="mt-3 flex justify-end border-t border-border/70 pt-3">
            <Button size="xs" variant="ghost-muted" onClick={() => void restoreBundledFrontend()}>
              <RotateCcwIcon />
              <span>
                <T>Restore stock T3 UI</T>
              </span>
            </Button>
          </div>
        ) : null}
      </div>
    </div>
  );
}
