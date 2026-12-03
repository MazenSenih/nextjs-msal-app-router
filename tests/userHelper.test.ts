import type { AccountInfo } from "@azure/msal-browser";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { extractInitials, getLoggedInUser, getUserClaims, isUserAllowed } from "@/msal/userHelper";
import { account } from "./support";

const mocks = vi.hoisted(() => ({ getMsalInstance: vi.fn(), getActiveAccount: vi.fn() }));
vi.mock("@/msal/msal", () => ({ getMsalInstance: mocks.getMsalInstance }));

beforeEach(() => {
  vi.clearAllMocks();
  vi.stubGlobal("window", {});
  mocks.getMsalInstance.mockReturnValue({ getActiveAccount: mocks.getActiveAccount });
  mocks.getActiveAccount.mockReturnValue(null);
});
afterEach(() => vi.unstubAllGlobals());

describe("user claims", () => {
  it("handles missing accounts and absent or malformed roles without granting access", () => {
    expect(getUserClaims(null)).toEqual([]);
    expect(getUserClaims(account())).toEqual([]);
    const malformed = { ...account(), idTokenClaims: { roles: "Admin" } } as unknown as AccountInfo;
    expect(getUserClaims(malformed)).toEqual([]);
    expect(isUserAllowed("Admin", null)).toBe(false);
  });

  it("uses string roles only and respects explicitly empty claims", () => {
    const current = { ...account(), idTokenClaims: { roles: ["Admin", 42, null, "Reader"] } } as unknown as AccountInfo;
    expect(getUserClaims(current)).toEqual(["Admin", "Reader"]);
    expect(isUserAllowed("Admin", current)).toBe(true);
    expect(isUserAllowed("Admin", current, [])).toBe(false);
    expect(isUserAllowed("", current, [""])).toBe(false);
  });

  it("uses the active account only when no account was supplied", () => {
    mocks.getActiveAccount.mockReturnValue({ ...account(), idTokenClaims: { roles: ["Reader"] } });
    expect(getUserClaims()).toEqual(["Reader"]);
    expect(getUserClaims(null)).toEqual([]);
  });

  it("does not access browser MSAL state during server rendering", () => {
    vi.stubGlobal("window", undefined);
    expect(getLoggedInUser()).toBeNull();
    expect(getUserClaims()).toEqual([]);
    expect(mocks.getMsalInstance).not.toHaveBeenCalled();
  });
});

describe("extractInitials", () => {
  it.each([
    [null, ""], [undefined, ""], ["   ", ""],
    ["Example User", "EU"], ["example.user@example.com", "EU"],
    ["EXT, Example User", "EU"], ["Élodie Smith", "ÉS"],
  ])("handles %s", (name, expected) => {
    expect(extractInitials(name)).toBe(expected);
  });
});
