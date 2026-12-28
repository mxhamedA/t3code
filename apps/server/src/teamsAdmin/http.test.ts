import { expect, it } from "@effect/vitest";
import { describe } from "vite-plus/test";

import {
  DEFAULT_TEAMS_ADMIN_BASE_URL,
  extractSessionTokenFromInput,
  extractSessionTokenFromSetCookie,
  normalizeTeamsAdminBaseUrl,
  validateTeamsAdminProxyPath,
  validateTeamsPredictProxyPath,
} from "./http.ts";

const VALID_TOKEN = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklm0123";

describe("teamsAdmin http helpers", () => {
  it("normalizes https and loopback origins while rejecting unsafe schemes", () => {
    expect(normalizeTeamsAdminBaseUrl("")).toBe(DEFAULT_TEAMS_ADMIN_BASE_URL);
    expect(normalizeTeamsAdminBaseUrl("https://www.256teams.com/admin")).toBe(
      "https://www.256teams.com",
    );
    expect(normalizeTeamsAdminBaseUrl("http://127.0.0.1:8787/foo")).toBe("http://127.0.0.1:8787");
    expect(normalizeTeamsAdminBaseUrl("http://www.256teams.com")).toBeNull();
    expect(normalizeTeamsAdminBaseUrl("https://user:pass@www.256teams.com")).toBeNull();
    expect(normalizeTeamsAdminBaseUrl("javascript:alert(1)")).toBeNull();
  });

  it("extracts valid 43-char session tokens from raw input and cookie headers", () => {
    expect(extractSessionTokenFromInput(VALID_TOKEN)).toBe(VALID_TOKEN);
    expect(
      extractSessionTokenFromInput(`__Host-world256_session=${VALID_TOKEN}; Path=/; HttpOnly`),
    ).toBe(VALID_TOKEN);
    expect(extractSessionTokenFromInput("too-short")).toBeNull();

    expect(
      extractSessionTokenFromSetCookie(
        `other=1; Path=/, __Host-world256_session=${VALID_TOKEN}; Path=/; Secure; HttpOnly; SameSite=Lax`,
      ),
    ).toBe(VALID_TOKEN);
    expect(
      extractSessionTokenFromSetCookie([
        "theme=dark; Path=/",
        `__Host-world256_session=${VALID_TOKEN}; Path=/`,
      ]),
    ).toBe(VALID_TOKEN);
    expect(extractSessionTokenFromSetCookie(undefined)).toBeNull();
  });

  it("validates allowed admin proxy paths and blocks traversal or unknown routes", () => {
    const uuid = "123e4567-e89b-12d3-a456-426614174000";
    expect(validateTeamsAdminProxyPath("overview")).toBe("overview");
    expect(validateTeamsAdminProxyPath("feedback")).toBe("feedback");
    expect(validateTeamsAdminProxyPath(`feedback/${uuid}`)).toBe(`feedback/${uuid}`);
    expect(validateTeamsAdminProxyPath(`feedback/${uuid}/screenshot`)).toBe(
      `feedback/${uuid}/screenshot`,
    );
    expect(validateTeamsAdminProxyPath(`accounts/${uuid}/balances`)).toBe(
      `accounts/${uuid}/balances`,
    );
    expect(validateTeamsAdminProxyPath(`accounts/${uuid}/card-loans`)).toBe(
      `accounts/${uuid}/card-loans`,
    );
    expect(validateTeamsAdminProxyPath("username-rules")).toBe("username-rules");
    expect(validateTeamsAdminProxyPath("history")).toBe("history");
    expect(validateTeamsAdminProxyPath("card-designs/player-ronaldo-9")).toBe(
      "card-designs/player-ronaldo-9",
    );
    expect(validateTeamsAdminProxyPath("predictor/custom-fixtures")).toBe(
      "predictor/custom-fixtures",
    );
    expect(validateTeamsAdminProxyPath("predictor/custom-fixtures/900000001/result")).toBe(
      "predictor/custom-fixtures/900000001/result",
    );
    expect(validateTeamsAdminProxyPath("predictor/custom-fixtures/900000001/override")).toBe(
      "predictor/custom-fixtures/900000001/override",
    );

    expect(validateTeamsAdminProxyPath("")).toBeNull();
    expect(validateTeamsAdminProxyPath("../challenge/login")).toBeNull();
    expect(validateTeamsAdminProxyPath("card-designs/not-player")).toBeNull();
    expect(validateTeamsAdminProxyPath("feedback/not-a-uuid")).toBeNull();
    expect(validateTeamsAdminProxyPath(`accounts/${uuid}/unknown`)).toBeNull();
    expect(validateTeamsAdminProxyPath("overview?foo=bar")).toBeNull();
    expect(validateTeamsAdminProxyPath("predictor/custom-fixtures/abc/result")).toBeNull();
    expect(validateTeamsAdminProxyPath("predictor/custom-fixtures/900000001/delete")).toBeNull();
  });

  it("validates predictor proxy paths and blocks destructive league deletes", () => {
    const uuid = "123e4567-e89b-12d3-a456-426614174000";
    expect(validateTeamsPredictProxyPath("landing", "GET")).toBe("landing");
    expect(validateTeamsPredictProxyPath("leagues/amenyah-predictor-league", "GET")).toBe(
      "leagues/amenyah-predictor-league",
    );
    expect(validateTeamsPredictProxyPath("slates/fixtures", "GET")).toBe("slates/fixtures");
    expect(validateTeamsPredictProxyPath("slates", "POST")).toBe("slates");
    expect(
      validateTeamsPredictProxyPath(
        `leagues/amenyah-predictor-league/weeks/16/members/${uuid}/scores`,
        "GET",
      ),
    ).toBe(`leagues/amenyah-predictor-league/weeks/16/members/${uuid}/scores`);
    expect(
      validateTeamsPredictProxyPath(`leagues/amenyah-predictor-league/members/${uuid}`, "DELETE"),
    ).toBe(`leagues/amenyah-predictor-league/members/${uuid}`);

    expect(validateTeamsPredictProxyPath("leagues/amenyah-predictor-league", "DELETE")).toBeNull();
    expect(validateTeamsPredictProxyPath("../admin/overview", "GET")).toBeNull();
  });
});
