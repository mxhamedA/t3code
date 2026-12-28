import { T, useGT } from "gt-react";
import {
  CalendarPlusIcon,
  CheckCircle2Icon,
  ClockIcon,
  ExternalLinkIcon,
  LockIcon,
  PlusIcon,
  SearchIcon,
  Trash2Icon,
  XIcon,
} from "lucide-react";
import { type FormEvent, useState } from "react";

import { Badge } from "~/components/ui/badge";
import { Button } from "~/components/ui/button";
import { Input } from "~/components/ui/input";
import {
  Select,
  SelectItem,
  SelectPopup,
  SelectTrigger,
  SelectValue,
} from "~/components/ui/select";
import { Spinner } from "~/components/ui/spinner";
import { toastManager } from "~/components/ui/toast";

import {
  type AiFixtureMatch,
  type AiFixtureResultSuggestion,
  type CustomFixtureOddsInput,
  newCommandId,
  type PredictFixtureItem,
  teamsAdminClient,
} from "./teamsAdminClient";

export const CUSTOM_FIXTURE_ID_MIN = 900_000_000;
export const CUSTOM_FIXTURE_ID_MAX = 999_999_999;

export function isCustomPredictorFixture(fixtureId: number): boolean {
  return fixtureId >= CUSTOM_FIXTURE_ID_MIN && fixtureId <= CUSTOM_FIXTURE_ID_MAX;
}

export function previewOutcomePoints(decimalOddsRaw: string): number | null {
  const odd = Number.parseFloat(decimalOddsRaw);
  if (!Number.isFinite(odd) || odd <= 1.01 || odd > 250) return null;
  return Math.min(999, Math.max(3, Math.round(odd * 2)));
}

export function epochToDatetimeLocal(epochMs: number | null | undefined): string {
  if (!epochMs || !Number.isFinite(epochMs)) return "";
  const date = new Date(epochMs);
  const pad = (n: number) => String(n).padStart(2, "0");
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}T${pad(date.getHours())}:${pad(date.getMinutes())}`;
}

export function parseDatetimeLocalToEpoch(value: string): number | null {
  if (!value.trim()) return null;
  const parsed = Date.parse(value.trim());
  return Number.isFinite(parsed) && parsed > 0 ? parsed : null;
}

function parseOddsTriplet(
  homeRaw: string,
  drawRaw: string,
  awayRaw: string,
  bookmakerRaw: string,
): { readonly valid: boolean; readonly odds: CustomFixtureOddsInput | null } {
  const anyEntered =
    homeRaw.trim().length > 0 || drawRaw.trim().length > 0 || awayRaw.trim().length > 0;
  if (!anyEntered) return { valid: true, odds: null };
  const home = Number.parseFloat(homeRaw);
  const draw = Number.parseFloat(drawRaw);
  const away = Number.parseFloat(awayRaw);
  if (
    !Number.isFinite(home) ||
    home <= 1.01 ||
    home > 250 ||
    !Number.isFinite(draw) ||
    draw <= 1.01 ||
    draw > 250 ||
    !Number.isFinite(away) ||
    away <= 1.01 ||
    away > 250
  ) {
    return { valid: false, odds: null };
  }
  return {
    valid: true,
    odds: {
      home: Number(home.toFixed(2)),
      draw: Number(draw.toFixed(2)),
      away: Number(away.toFixed(2)),
      ...(bookmakerRaw.trim() ? { bookmaker: bookmakerRaw.trim() } : {}),
    },
  };
}

function formatRoundLabel(gw: number, roundLabels: Readonly<Record<string, string>>): string {
  const custom = roundLabels[String(gw)];
  if (custom) return custom;
  return gw >= 100 ? `UCL R${gw - 100}` : `GW ${gw}`;
}

interface EditableAiMatch {
  readonly key: string;
  readonly homeTeam: string;
  readonly awayTeam: string;
  readonly competitionName: string;
  readonly competitionCountry: string;
  readonly kickoffLocal: string;
  readonly homeOdds: string;
  readonly drawOdds: string;
  readonly awayOdds: string;
  readonly bookmaker: string;
  readonly sourceUrl: string | null;
  readonly notes: string;
  readonly addedFixtureId: number | null;
}

function toEditableMatch(match: AiFixtureMatch, index: number): EditableAiMatch {
  return {
    key: `${index}:${match.homeTeam}:${match.awayTeam}`,
    homeTeam: match.homeTeam,
    awayTeam: match.awayTeam,
    competitionName: match.competitionName,
    competitionCountry: match.competitionCountry,
    kickoffLocal: epochToDatetimeLocal(match.kickoffTime),
    homeOdds: match.homeOdds !== null ? String(match.homeOdds) : "",
    drawOdds: match.drawOdds !== null ? String(match.drawOdds) : "",
    awayOdds: match.awayOdds !== null ? String(match.awayOdds) : "",
    bookmaker: match.bookmaker ?? "",
    sourceUrl: match.sourceUrl,
    notes: match.notes,
    addedFixtureId: null,
  };
}

const AI_PRESET_QUERIES = [
  "Baller League UK next matchday fixtures and 1X2 odds",
  "Kings League next fixtures and 1X2 odds",
  "Biggest weekend football matches and Bet365 1X2 odds",
  "EFL Championship and FA Cup next fixtures and odds",
] as const;

export function PredictorCustomAiPanel(props: {
  readonly leagueId: string;
  readonly season: number;
  readonly defaultGameweek: number;
  readonly availableGameweeks: ReadonlyArray<number>;
  readonly roundLabels: Readonly<Record<string, string>>;
  readonly fetchedAt: number;
  readonly onFixtureSaved: () => void;
}) {
  const gt = useGT();
  const [gameweek, setGameweek] = useState(props.defaultGameweek);
  const [roundTitle, setRoundTitle] = useState("");

  // Built-in AI lookup state
  const [aiQuery, setAiQuery] = useState("Baller League UK next matchday fixtures and 1X2 odds");
  const [aiLoading, setAiLoading] = useState(false);
  const [aiError, setAiError] = useState<string | null>(null);
  const [aiSummary, setAiSummary] = useState<string | null>(null);
  const [aiDurationMs, setAiDurationMs] = useState<number | null>(null);
  const [aiDrafts, setAiDrafts] = useState<ReadonlyArray<EditableAiMatch>>([]);
  const [savingKey, setSavingKey] = useState<string | null>(null);
  const [publishNotice, setPublishNotice] = useState<string | null>(null);

  // Manual custom match composer state
  const [homeTeam, setHomeTeam] = useState("");
  const [awayTeam, setAwayTeam] = useState("");
  const [competitionName, setCompetitionName] = useState("Baller League UK");
  const [competitionCountry, setCompetitionCountry] = useState("England");
  const [kickoffLocal, setKickoffLocal] = useState(() =>
    epochToDatetimeLocal(props.fetchedAt + 24 * 60 * 60 * 1000),
  );
  const [homeOdds, setHomeOdds] = useState("");
  const [drawOdds, setDrawOdds] = useState("");
  const [awayOdds, setAwayOdds] = useState("");
  const [bookmaker, setBookmaker] = useState("");
  const [manualBusy, setManualBusy] = useState(false);
  const [manualError, setManualError] = useState<string | null>(null);

  async function runAiSearch(queryText: string) {
    const trimmed = queryText.trim();
    if (trimmed.length < 2) {
      setAiError(gt`Enter a match, league, or event to look up.`);
      return;
    }
    setAiLoading(true);
    setAiError(null);
    setPublishNotice(null);
    try {
      const response = await teamsAdminClient.aiLookupFixtures({
        query: trimmed,
        roundLabel: formatRoundLabel(gameweek, props.roundLabels),
        maxMatches: 8,
      });
      setAiSummary(response.summary);
      setAiDurationMs(response.durationMs);
      setAiDrafts(response.matches.map((item, idx) => toEditableMatch(item, idx)));
    } catch (cause) {
      setAiError(cause instanceof Error ? cause.message : gt`Built-in AI lookup failed.`);
    }
    setAiLoading(false);
  }

  function handleAiSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    void runAiSearch(aiQuery);
  }

  function updateDraft(key: string, patch: Partial<EditableAiMatch>) {
    setAiDrafts((current) =>
      current.map((draft) => (draft.key === key ? { ...draft, ...patch } : draft)),
    );
  }

  async function publishDraft(draft: EditableAiMatch) {
    const kickoffTime = parseDatetimeLocalToEpoch(draft.kickoffLocal);
    if (!kickoffTime) {
      setAiError(gt`Set a valid kickoff date/time for ${draft.homeTeam} vs ${draft.awayTeam}.`);
      return;
    }
    const parsedOdds = parseOddsTriplet(
      draft.homeOdds,
      draft.drawOdds,
      draft.awayOdds,
      draft.bookmaker,
    );
    if (!parsedOdds.valid) {
      setAiError(gt`Decimal odds must be between 1.02 and 250 (or leave all three blank).`);
      return;
    }
    setSavingKey(draft.key);
    setAiError(null);
    setPublishNotice(null);
    try {
      const result = await teamsAdminClient.saveCustomFixture({
        leagueId: props.leagueId,
        season: props.season,
        gameweek,
        homeTeam: draft.homeTeam,
        awayTeam: draft.awayTeam,
        competitionName: draft.competitionName || "Custom Match",
        competitionCountry: draft.competitionCountry || "Custom",
        kickoffTime,
        ...(roundTitle.trim() ? { title: roundTitle.trim() } : {}),
        ...(parsedOdds.odds ? { odds: parsedOdds.odds } : {}),
        commandId: newCommandId(),
        reason: `Add custom match via AI lookup: ${draft.homeTeam} vs ${draft.awayTeam}`,
      });
      updateDraft(draft.key, { addedFixtureId: result.fixtureId });
      toastManager.add({
        type: "success",
        title: gt`Custom match added`,
        description: gt`${draft.homeTeam} vs ${draft.awayTeam} added to ${formatRoundLabel(gameweek, props.roundLabels)} (#${result.fixtureId}).`,
      });
      props.onFixtureSaved();
    } catch (cause) {
      const message = cause instanceof Error ? cause.message : gt`Could not save custom match.`;
      if (/not found/i.test(message)) {
        setPublishNotice(
          gt`256teams backend does not have the custom-fixtures endpoint deployed yet. Merge and deploy the world-256-knockout custom-fixtures PR to publish directly from here.`,
        );
      } else {
        setAiError(message);
      }
    }
    setSavingKey(null);
  }

  async function handleManualSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const h = homeTeam.trim();
    const a = awayTeam.trim();
    if (!h || !a) {
      setManualError(gt`Enter both Home and Away team names.`);
      return;
    }
    if (h.toLowerCase() === a.toLowerCase()) {
      setManualError(gt`Home and Away teams must be different.`);
      return;
    }
    const kickoffTime = parseDatetimeLocalToEpoch(kickoffLocal);
    if (!kickoffTime) {
      setManualError(gt`Choose a valid kickoff date and time.`);
      return;
    }
    const parsedOdds = parseOddsTriplet(homeOdds, drawOdds, awayOdds, bookmaker);
    if (!parsedOdds.valid) {
      setManualError(gt`Decimal odds must be between 1.02 and 250 (or leave all three blank).`);
      return;
    }
    setManualBusy(true);
    setManualError(null);
    setPublishNotice(null);
    try {
      const result = await teamsAdminClient.saveCustomFixture({
        leagueId: props.leagueId,
        season: props.season,
        gameweek,
        homeTeam: h,
        awayTeam: a,
        competitionName: competitionName.trim() || "Custom Match",
        competitionCountry: competitionCountry.trim() || "Custom",
        kickoffTime,
        ...(roundTitle.trim() ? { title: roundTitle.trim() } : {}),
        ...(parsedOdds.odds ? { odds: parsedOdds.odds } : {}),
        commandId: newCommandId(),
        reason: `Add custom match: ${h} vs ${a}`,
      });
      setHomeTeam("");
      setAwayTeam("");
      setHomeOdds("");
      setDrawOdds("");
      setAwayOdds("");
      toastManager.add({
        type: "success",
        title: gt`Custom match added`,
        description: gt`${h} vs ${a} published to ${formatRoundLabel(gameweek, props.roundLabels)} (#${result.fixtureId}).`,
      });
      props.onFixtureSaved();
    } catch (cause) {
      const message = cause instanceof Error ? cause.message : gt`Could not save custom match.`;
      if (/not found/i.test(message)) {
        setPublishNotice(
          gt`256teams backend does not have the custom-fixtures endpoint deployed yet. Merge and deploy the world-256-knockout custom-fixtures PR to publish directly from here.`,
        );
      } else {
        setManualError(message);
      }
    }
    setManualBusy(false);
  }

  const manualHomePts = previewOutcomePoints(homeOdds);
  const manualDrawPts = previewOutcomePoints(drawOdds);
  const manualAwayPts = previewOutcomePoints(awayOdds);

  return (
    <div className="space-y-4">
      {/* Shared target round bar */}
      <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-border bg-card p-3">
        <div className="flex flex-wrap items-center gap-2">
          <span className="text-xs font-medium text-foreground">
            <T>Target round</T>
          </span>
          <div className="w-36">
            <Select
              value={String(gameweek)}
              onValueChange={(value) => {
                if (!value) return;
                const parsed = Number.parseInt(value, 10);
                if (Number.isInteger(parsed)) setGameweek(parsed);
              }}
            >
              <SelectTrigger size="compact">
                <SelectValue />
              </SelectTrigger>
              <SelectPopup>
                {props.availableGameweeks.map((gw) => (
                  <SelectItem key={gw} value={String(gw)}>
                    {formatRoundLabel(gw, props.roundLabels)}
                  </SelectItem>
                ))}
              </SelectPopup>
            </Select>
          </div>
          <div className="w-48">
            <Input
              size="compact"
              placeholder={gt`Optional round title`}
              value={roundTitle}
              onChange={(event) => setRoundTitle(event.target.value)}
            />
          </div>
        </div>
        <Badge variant="outline" size="sm">
          <T>API-Football cron safe</T>
        </Badge>
      </div>

      {publishNotice ? (
        <div className="rounded-lg border border-warning/40 bg-warning/10 p-3 text-xs text-foreground">
          {publishNotice}
        </div>
      ) : null}

      {/* Built-in AI Fixture & Odds Finder */}
      <div className="space-y-3 rounded-lg border border-border bg-card p-3.5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-1.5 text-sm font-semibold text-foreground">
            <SearchIcon className="size-4 text-primary" />
            <span>
              <T>Built-in AI Match & Odds Finder</T>
            </span>
          </div>
          {aiDurationMs !== null ? (
            <Badge variant="secondary" size="sm">
              {gt`Live search · ${Math.max(1, Math.round(aiDurationMs / 1000))}s`}
            </Badge>
          ) : (
            <Badge variant="outline" size="sm">
              <T>Read-only live web search</T>
            </Badge>
          )}
        </div>

        <p className="text-xs text-muted-foreground">
          <T>
            Search any non-API event (Baller League UK, Kings League, charity matches, cups) to
            auto-fetch kickoffs, UK bookmaker 1X2 odds, and 256teams points without prompting.
          </T>
        </p>

        <form onSubmit={handleAiSubmit} className="flex flex-wrap items-center gap-2">
          <div className="min-w-60 flex-1">
            <Input
              size="compact"
              placeholder={gt`e.g. Baller League UK next matchday fixtures and odds`}
              value={aiQuery}
              onChange={(event) => setAiQuery(event.target.value)}
            />
          </div>
          <Button type="submit" size="xs" variant="default" disabled={aiLoading}>
            {aiLoading ? <Spinner /> : <SearchIcon />}
            <span>{aiLoading ? <T>Searching live…</T> : <T>Find matches & odds</T>}</span>
          </Button>
        </form>

        <div className="flex flex-wrap items-center gap-1.5">
          {AI_PRESET_QUERIES.map((preset) => (
            <Button
              key={preset}
              size="xs"
              variant="ghost-muted"
              disabled={aiLoading}
              onClick={() => {
                setAiQuery(preset);
                void runAiSearch(preset);
              }}
            >
              {preset}
            </Button>
          ))}
        </div>

        {aiError ? <p className="text-xs text-destructive-foreground">{aiError}</p> : null}

        {aiSummary ? (
          <div className="rounded-md border border-border/70 bg-muted/35 p-2.5 text-xs text-foreground">
            {aiSummary}
          </div>
        ) : null}

        {aiDrafts.length > 0 ? (
          <div className="space-y-2.5">
            {aiDrafts.map((draft) => {
              const hPts = previewOutcomePoints(draft.homeOdds);
              const dPts = previewOutcomePoints(draft.drawOdds);
              const aPts = previewOutcomePoints(draft.awayOdds);
              const isSaving = savingKey === draft.key;
              return (
                <div
                  key={draft.key}
                  className="space-y-2 rounded-md border border-border/80 bg-background/60 p-3"
                >
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex flex-wrap items-center gap-1.5">
                      <Badge variant="outline" size="sm">
                        {draft.competitionName}
                      </Badge>
                      {hPts && dPts && aPts ? (
                        <Badge variant="secondary" size="sm">
                          {gt`Pts: H ${hPts} · D ${dPts} · A ${aPts}`}
                        </Badge>
                      ) : (
                        <Badge variant="outline" size="sm">
                          <T>Default difficulty pts</T>
                        </Badge>
                      )}
                      {draft.sourceUrl ? (
                        <a
                          href={draft.sourceUrl}
                          target="_blank"
                          rel="noreferrer"
                          className="inline-flex items-center gap-1 text-2xs text-muted-foreground hover:text-foreground"
                        >
                          <ExternalLinkIcon className="size-3" />
                          <span>{draft.bookmaker || gt`Source`}</span>
                        </a>
                      ) : null}
                    </div>

                    {draft.addedFixtureId ? (
                      <Badge variant="success" size="sm">
                        <CheckCircle2Icon className="size-3" />
                        <span>{gt`Added #${draft.addedFixtureId}`}</span>
                      </Badge>
                    ) : (
                      <Button
                        size="xs"
                        variant="default"
                        disabled={isSaving}
                        onClick={() => void publishDraft(draft)}
                      >
                        {isSaving ? <Spinner /> : <CalendarPlusIcon />}
                        <span>
                          <T>Add to round</T>
                        </span>
                      </Button>
                    )}
                  </div>

                  <div className="grid grid-cols-1 gap-2 sm:grid-cols-3">
                    <Input
                      size="compact"
                      placeholder={gt`Home team`}
                      value={draft.homeTeam}
                      onChange={(event) => updateDraft(draft.key, { homeTeam: event.target.value })}
                    />
                    <Input
                      size="compact"
                      placeholder={gt`Away team`}
                      value={draft.awayTeam}
                      onChange={(event) => updateDraft(draft.key, { awayTeam: event.target.value })}
                    />
                    <Input
                      size="compact"
                      type="datetime-local"
                      value={draft.kickoffLocal}
                      onChange={(event) =>
                        updateDraft(draft.key, { kickoffLocal: event.target.value })
                      }
                    />
                  </div>

                  <div className="grid grid-cols-2 gap-2 sm:grid-cols-4">
                    <Input
                      size="compact"
                      font="mono"
                      placeholder={gt`Home odds (e.g. 2.10)`}
                      value={draft.homeOdds}
                      onChange={(event) => updateDraft(draft.key, { homeOdds: event.target.value })}
                    />
                    <Input
                      size="compact"
                      font="mono"
                      placeholder={gt`Draw odds (e.g. 3.80)`}
                      value={draft.drawOdds}
                      onChange={(event) => updateDraft(draft.key, { drawOdds: event.target.value })}
                    />
                    <Input
                      size="compact"
                      font="mono"
                      placeholder={gt`Away odds (e.g. 3.10)`}
                      value={draft.awayOdds}
                      onChange={(event) => updateDraft(draft.key, { awayOdds: event.target.value })}
                    />
                    <Input
                      size="compact"
                      placeholder={gt`Bookmaker`}
                      value={draft.bookmaker}
                      onChange={(event) =>
                        updateDraft(draft.key, { bookmaker: event.target.value })
                      }
                    />
                  </div>

                  {draft.notes ? (
                    <div className="text-2xs text-muted-foreground">{draft.notes}</div>
                  ) : null}
                </div>
              );
            })}
          </div>
        ) : null}
      </div>

      {/* Manual Custom Match Form */}
      <form
        onSubmit={(event) => void handleManualSubmit(event)}
        className="space-y-3 rounded-lg border border-border bg-card p-3.5"
      >
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-1.5 text-sm font-semibold text-foreground">
            <PlusIcon className="size-4" />
            <span>
              <T>Add Custom Match Manually</T>
            </span>
          </div>
          {manualHomePts && manualDrawPts && manualAwayPts ? (
            <Badge variant="secondary" size="sm">
              {gt`Pts: H ${manualHomePts} · D ${manualDrawPts} · A ${manualAwayPts} (+5 exact)`}
            </Badge>
          ) : null}
        </div>

        <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
          <Input
            size="compact"
            placeholder={gt`Home team (e.g. N5 FC)`}
            value={homeTeam}
            onChange={(event) => setHomeTeam(event.target.value)}
          />
          <Input
            size="compact"
            placeholder={gt`Away team (e.g. MVPs United)`}
            value={awayTeam}
            onChange={(event) => setAwayTeam(event.target.value)}
          />
          <Input
            size="compact"
            placeholder={gt`Competition (e.g. Baller League UK)`}
            value={competitionName}
            onChange={(event) => setCompetitionName(event.target.value)}
          />
          <Input
            size="compact"
            placeholder={gt`Country / Region (e.g. England)`}
            value={competitionCountry}
            onChange={(event) => setCompetitionCountry(event.target.value)}
          />
          <Input
            size="compact"
            type="datetime-local"
            value={kickoffLocal}
            onChange={(event) => setKickoffLocal(event.target.value)}
          />
          <Input
            size="compact"
            placeholder={gt`Bookmaker name (optional)`}
            value={bookmaker}
            onChange={(event) => setBookmaker(event.target.value)}
          />
        </div>

        <div className="grid grid-cols-3 gap-2">
          <Input
            size="compact"
            font="mono"
            placeholder={gt`Home decimal odds`}
            value={homeOdds}
            onChange={(event) => setHomeOdds(event.target.value)}
          />
          <Input
            size="compact"
            font="mono"
            placeholder={gt`Draw decimal odds`}
            value={drawOdds}
            onChange={(event) => setDrawOdds(event.target.value)}
          />
          <Input
            size="compact"
            font="mono"
            placeholder={gt`Away decimal odds`}
            value={awayOdds}
            onChange={(event) => setAwayOdds(event.target.value)}
          />
        </div>

        {manualError ? <p className="text-xs text-destructive-foreground">{manualError}</p> : null}

        <div className="flex justify-end">
          <Button type="submit" size="xs" variant="default" disabled={manualBusy}>
            {manualBusy ? <Spinner /> : <CalendarPlusIcon />}
            <span>
              <T>Add custom match to round</T>
            </span>
          </Button>
        </div>
      </form>
    </div>
  );
}

export function PredictorFixtureInlineControls(props: {
  readonly fixture: PredictFixtureItem;
  readonly aiSuggestion?: AiFixtureResultSuggestion | undefined;
  readonly onClose: () => void;
  readonly onMutated: () => void;
}) {
  const gt = useGT();
  const isCustom = isCustomPredictorFixture(props.fixture.fixture_id);

  const existingHomeOdd = props.fixture.outcome_odds?.find(
    (o) => o.outcome === "home",
  )?.decimalOdds;
  const existingDrawOdd = props.fixture.outcome_odds?.find(
    (o) => o.outcome === "draw",
  )?.decimalOdds;
  const existingAwayOdd = props.fixture.outcome_odds?.find(
    (o) => o.outcome === "away",
  )?.decimalOdds;

  const [homeScore, setHomeScore] = useState(
    props.aiSuggestion?.homeScore !== null && props.aiSuggestion?.homeScore !== undefined
      ? String(props.aiSuggestion.homeScore)
      : props.fixture.actual_home_score !== null
        ? String(props.fixture.actual_home_score)
        : "0",
  );
  const [awayScore, setAwayScore] = useState(
    props.aiSuggestion?.awayScore !== null && props.aiSuggestion?.awayScore !== undefined
      ? String(props.aiSuggestion.awayScore)
      : props.fixture.actual_away_score !== null
        ? String(props.fixture.actual_away_score)
        : "0",
  );
  const [status, setStatus] = useState<"FT" | "AET" | "PEN">(
    props.aiSuggestion?.status === "AET" || props.aiSuggestion?.status === "PEN"
      ? props.aiSuggestion.status
      : "FT",
  );
  const [kickoffLocal, setKickoffLocal] = useState(() =>
    epochToDatetimeLocal(props.fixture.kickoff_time),
  );
  const [homeOdds, setHomeOdds] = useState(existingHomeOdd ? String(existingHomeOdd) : "");
  const [drawOdds, setDrawOdds] = useState(existingDrawOdd ? String(existingDrawOdd) : "");
  const [awayOdds, setAwayOdds] = useState(existingAwayOdd ? String(existingAwayOdd) : "");
  const [bookmaker, setBookmaker] = useState(props.fixture.odds_bookmaker_name ?? "");
  const [reason, setReason] = useState("");
  const [busy, setBusy] = useState(false);
  const [confirmDelete, setConfirmDelete] = useState(false);
  const [error, setError] = useState<string | null>(null);

  async function handleSettle(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const h = Number.parseInt(homeScore, 10);
    const a = Number.parseInt(awayScore, 10);
    if (
      !Number.isSafeInteger(h) ||
      h < 0 ||
      h > 25 ||
      !Number.isSafeInteger(a) ||
      a < 0 ||
      a > 25
    ) {
      setError(gt`Enter whole numbers from 0 to 25.`);
      return;
    }
    setBusy(true);
    setError(null);
    try {
      const result = await teamsAdminClient.settleFixtureResult(props.fixture.fixture_id, {
        homeScore: h,
        awayScore: a,
        status,
        commandId: newCommandId(),
        ...(reason.trim() ? { reason: reason.trim() } : {}),
      });
      toastManager.add({
        type: "success",
        title: gt`Match settled & graded`,
        description: gt`${props.fixture.home_team} ${result.homeScore}-${result.awayScore} ${props.fixture.away_team} (${result.status}). Points recalculated across all members.`,
      });
      props.onMutated();
      props.onClose();
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : gt`Could not settle match result.`);
    }
    setBusy(false);
  }

  async function handleOverride(lockNow = false) {
    const parsedKickoff = lockNow ? undefined : parseDatetimeLocalToEpoch(kickoffLocal);
    if (!lockNow && !parsedKickoff) {
      setError(gt`Enter a valid kickoff date/time.`);
      return;
    }
    const parsedOdds = parseOddsTriplet(homeOdds, drawOdds, awayOdds, bookmaker);
    if (!parsedOdds.valid) {
      setError(gt`Decimal odds must be between 1.02 and 250 (or leave blank).`);
      return;
    }
    setBusy(true);
    setError(null);
    try {
      await teamsAdminClient.overrideFixture(props.fixture.fixture_id, {
        ...(lockNow ? { lockAction: "lock" } : { kickoffTime: parsedKickoff ?? undefined }),
        ...(parsedOdds.odds ? { odds: parsedOdds.odds } : {}),
        commandId: newCommandId(),
        ...(reason.trim() ? { reason: reason.trim() } : {}),
      });
      toastManager.add({
        type: "success",
        title: lockNow ? gt`Fixture locked` : gt`Fixture override saved`,
      });
      props.onMutated();
      props.onClose();
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : gt`Could not save fixture override.`);
    }
    setBusy(false);
  }

  async function handleDelete() {
    setBusy(true);
    setError(null);
    try {
      await teamsAdminClient.overrideFixture(props.fixture.fixture_id, {
        operation: "delete",
        commandId: newCommandId(),
        reason:
          reason.trim() ||
          `Remove custom match ${props.fixture.home_team} vs ${props.fixture.away_team}`,
      });
      toastManager.add({
        type: "success",
        title: gt`Custom match removed`,
      });
      props.onMutated();
      props.onClose();
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : gt`Could not remove custom match.`);
    }
    setBusy(false);
  }

  const previewH = previewOutcomePoints(homeOdds);
  const previewD = previewOutcomePoints(drawOdds);
  const previewA = previewOutcomePoints(awayOdds);

  return (
    <div className="mt-2.5 space-y-2.5 rounded-md border border-border/80 bg-muted/35 p-3">
      <div className="flex items-center justify-between gap-2">
        <span className="text-xs font-semibold text-foreground">
          {gt`Grade or override: ${props.fixture.home_team} vs ${props.fixture.away_team}`}
        </span>
        <Button
          size="icon-xs"
          variant="ghost-muted"
          aria-label={gt`Close fixture controls`}
          onClick={props.onClose}
        >
          <XIcon />
        </Button>
      </div>

      {props.aiSuggestion ? (
        <div className="flex flex-wrap items-center justify-between gap-2 rounded border border-border/70 bg-card px-2.5 py-1.5 text-2xs">
          <div className="flex flex-wrap items-center gap-1.5">
            <Badge variant="info" size="sm">
              {gt`AI ${props.aiSuggestion.status} (${props.aiSuggestion.confidence})`}
            </Badge>
            <span className="text-foreground">
              {props.aiSuggestion.homeScore !== null && props.aiSuggestion.awayScore !== null
                ? gt`Suggested score: ${props.aiSuggestion.homeScore}-${props.aiSuggestion.awayScore}`
                : props.aiSuggestion.notes}
            </span>
          </div>
          {props.aiSuggestion.sourceUrl ? (
            <a
              href={props.aiSuggestion.sourceUrl}
              target="_blank"
              rel="noreferrer"
              className="inline-flex items-center gap-1 text-muted-foreground hover:text-foreground"
            >
              <ExternalLinkIcon className="size-3" />
              <span>{props.aiSuggestion.sourceName || gt`Verify source`}</span>
            </a>
          ) : null}
        </div>
      ) : null}

      {/* Settle Final Score */}
      <form onSubmit={(event) => void handleSettle(event)} className="space-y-2">
        <div className="text-2xs font-medium text-muted-foreground">
          <T>Settle final score & grade all league predictions</T>
        </div>
        <div className="grid grid-cols-[64px_64px_86px_1fr_auto] gap-1.5">
          <Input
            size="compact"
            type="number"
            font="mono"
            value={homeScore}
            onChange={(event) => setHomeScore(event.target.value)}
          />
          <Input
            size="compact"
            type="number"
            font="mono"
            value={awayScore}
            onChange={(event) => setAwayScore(event.target.value)}
          />
          <Select
            value={status}
            onValueChange={(value) => {
              if (value === "FT" || value === "AET" || value === "PEN") setStatus(value);
            }}
          >
            <SelectTrigger size="compact">
              <SelectValue />
            </SelectTrigger>
            <SelectPopup>
              <SelectItem value="FT">FT</SelectItem>
              <SelectItem value="AET">AET</SelectItem>
              <SelectItem value="PEN">PEN</SelectItem>
            </SelectPopup>
          </Select>
          <Input
            size="compact"
            placeholder={gt`Optional audit reason`}
            value={reason}
            onChange={(event) => setReason(event.target.value)}
          />
          <Button type="submit" size="xs" variant="default" disabled={busy}>
            {busy ? <Spinner /> : <CheckCircle2Icon />}
            <span>
              <T>Confirm & Grade</T>
            </span>
          </Button>
        </div>
      </form>

      {/* Override kickoff / odds */}
      <div className="space-y-2 border-t border-border/60 pt-2">
        <div className="flex flex-wrap items-center justify-between gap-2 text-2xs font-medium text-muted-foreground">
          <span>
            <T>Override kickoff time or 1X2 decimal odds</T>
          </span>
          {previewH && previewD && previewA ? (
            <span className="font-mono text-foreground tabular-nums">
              {gt`Pts: H ${previewH} · D ${previewD} · A ${previewA}`}
            </span>
          ) : null}
        </div>
        <div className="grid grid-cols-1 gap-1.5 sm:grid-cols-5">
          <Input
            size="compact"
            type="datetime-local"
            value={kickoffLocal}
            onChange={(event) => setKickoffLocal(event.target.value)}
          />
          <Input
            size="compact"
            font="mono"
            placeholder={gt`H odds`}
            value={homeOdds}
            onChange={(event) => setHomeOdds(event.target.value)}
          />
          <Input
            size="compact"
            font="mono"
            placeholder={gt`D odds`}
            value={drawOdds}
            onChange={(event) => setDrawOdds(event.target.value)}
          />
          <Input
            size="compact"
            font="mono"
            placeholder={gt`A odds`}
            value={awayOdds}
            onChange={(event) => setAwayOdds(event.target.value)}
          />
          <Input
            size="compact"
            placeholder={gt`Bookmaker`}
            value={bookmaker}
            onChange={(event) => setBookmaker(event.target.value)}
          />
        </div>
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-1.5">
            <Button
              size="xs"
              variant="outline"
              disabled={busy}
              onClick={() => void handleOverride(false)}
            >
              <ClockIcon />
              <span>
                <T>Save override</T>
              </span>
            </Button>
            <Button
              size="xs"
              variant="ghost-muted"
              disabled={busy || props.fixture.locked === 1}
              onClick={() => void handleOverride(true)}
            >
              <LockIcon />
              <span>
                <T>Lock now</T>
              </span>
            </Button>
          </div>

          {isCustom ? (
            confirmDelete ? (
              <Button
                size="xs"
                variant="destructive"
                disabled={busy}
                onClick={() => void handleDelete()}
              >
                <Trash2Icon />
                <span>
                  <T>Confirm remove</T>
                </span>
              </Button>
            ) : (
              <Button
                size="xs"
                variant="ghost-muted"
                disabled={busy}
                onClick={() => setConfirmDelete(true)}
              >
                <Trash2Icon />
                <span>
                  <T>Remove match</T>
                </span>
              </Button>
            )
          ) : null}
        </div>
      </div>

      {error ? <p className="text-xs text-destructive-foreground">{error}</p> : null}
    </div>
  );
}
