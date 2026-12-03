import { InteractionRequiredAuthError, type IPublicClientApplication } from "@azure/msal-browser";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { getCurrentToken } from "@/msal/tokenFetcher";
import { account, deferred } from "./support";

vi.mock("@/msal/authConfig", () => ({ API_SCOPE: "api://unit-test/access" }));

function client() {
  const methods = {
    initialize: vi.fn().mockResolvedValue(undefined),
    getActiveAccount: vi.fn().mockReturnValue(account()),
    getAllAccounts: vi.fn().mockReturnValue([]),
    acquireTokenSilent: vi.fn().mockResolvedValue({ accessToken: "unit-test-token" }),
    acquireTokenPopup: vi.fn().mockResolvedValue({ accessToken: "unit-test-consented-token" }),
    acquireTokenRedirect: vi.fn().mockResolvedValue(undefined),
  };
  return { instance: methods as unknown as IPublicClientApplication, methods };
}

beforeEach(() => vi.stubGlobal("window", {}));
afterEach(() => vi.unstubAllGlobals());

describe("getCurrentToken", () => {
  it("shares concurrent requests for the same account and normalized scopes", async () => {
    const { instance, methods } = client();
    const result = deferred<{ accessToken: string }>();
    methods.acquireTokenSilent.mockReturnValue(result.promise);

    const first = getCurrentToken(instance, { scopes: [" scope.b ", "scope.a", "scope.b", ""] });
    const second = getCurrentToken(instance, { scopes: ["scope.a", "scope.b"] });
    await Promise.resolve();

    expect(methods.acquireTokenSilent).toHaveBeenCalledOnce();
    expect(methods.acquireTokenSilent).toHaveBeenCalledWith({
      account: account(), scopes: ["scope.a", "scope.b"],
    });
    result.resolve({ accessToken: "shared-token" });
    await expect(Promise.all([first, second])).resolves.toEqual(["shared-token", "shared-token"]);
  });

  it("removes a failed shared request so a later request can retry", async () => {
    const { instance, methods } = client();
    const failure = new Error("offline");
    methods.acquireTokenSilent.mockRejectedValueOnce(failure);

    const results = await Promise.allSettled([getCurrentToken(instance), getCurrentToken(instance)]);
    expect(results).toEqual([
      { status: "rejected", reason: failure },
      { status: "rejected", reason: failure },
    ]);
    expect(methods.acquireTokenSilent).toHaveBeenCalledOnce();
    await expect(getCurrentToken(instance)).resolves.toBe("unit-test-token");
    expect(methods.acquireTokenSilent).toHaveBeenCalledTimes(2);
  });

  it("never shares in-flight tokens across resource scopes or interaction policies", async () => {
    const { instance, methods } = client();
    const result = deferred<{ accessToken: string }>();
    methods.acquireTokenSilent.mockReturnValue(result.promise);
    const requests = [
      getCurrentToken(instance, { scopes: ["api://unit-test/access"] }),
      getCurrentToken(instance, { scopes: ["User.Read"] }),
      getCurrentToken(instance, { scopes: ["User.Read"], interaction: "popup" }),
    ];
    await Promise.resolve();
    expect(methods.acquireTokenSilent).toHaveBeenCalledTimes(3);
    result.resolve({ accessToken: "token" });
    await Promise.all(requests);
  });

  it("never shares in-flight tokens after the active account changes", async () => {
    const { instance, methods } = client();
    const result = deferred<{ accessToken: string }>();
    methods.acquireTokenSilent.mockReturnValue(result.promise);
    const first = getCurrentToken(instance);
    await Promise.resolve();
    methods.getActiveAccount.mockReturnValue(account("second"));
    const second = getCurrentToken(instance);
    await Promise.resolve();

    expect(methods.acquireTokenSilent).toHaveBeenCalledTimes(2);
    expect(methods.acquireTokenSilent.mock.calls.map(([request]) => request.account.localAccountId))
      .toEqual(["first", "second"]);
    result.resolve({ accessToken: "token" });
    await Promise.all([first, second]);
  });

  it("propagates consent errors without opening an interactive flow by default", async () => {
    const { instance, methods } = client();
    const failure = new InteractionRequiredAuthError("consent_required");
    methods.acquireTokenSilent.mockRejectedValue(failure);

    await expect(getCurrentToken(instance)).rejects.toBe(failure);
    expect(methods.acquireTokenPopup).not.toHaveBeenCalled();
    expect(methods.acquireTokenRedirect).not.toHaveBeenCalled();
  });

  it.each(["popup", "redirect"] as const)("does not turn a network failure into a %s", async (interaction) => {
    const { instance, methods } = client();
    const failure = new Error("network unavailable");
    methods.acquireTokenSilent.mockRejectedValue(failure);

    await expect(getCurrentToken(instance, { interaction })).rejects.toBe(failure);
    expect(methods.acquireTokenPopup).not.toHaveBeenCalled();
    expect(methods.acquireTokenRedirect).not.toHaveBeenCalled();
  });

  it.each(["popup", "redirect"] as const)("preserves the account and requested API scopes during explicit %s consent", async (interaction) => {
    const { instance, methods } = client();
    methods.acquireTokenSilent.mockRejectedValue(new InteractionRequiredAuthError("consent_required"));

    await expect(getCurrentToken(instance, { scopes: ["api://unit-test/custom"], interaction }))
      .resolves.toBe(interaction === "popup" ? "unit-test-consented-token" : null);
    const interactive = interaction === "popup" ? methods.acquireTokenPopup : methods.acquireTokenRedirect;
    expect(interactive).toHaveBeenCalledWith({ account: account(), scopes: ["api://unit-test/custom"] });
  });

  it("does not contact MSAL during server rendering or without an account", async () => {
    const { instance, methods } = client();
    vi.stubGlobal("window", undefined);
    await expect(getCurrentToken(instance)).resolves.toBeNull();
    expect(methods.initialize).not.toHaveBeenCalled();

    vi.stubGlobal("window", {});
    methods.getActiveAccount.mockReturnValue(null);
    await expect(getCurrentToken(instance)).resolves.toBeNull();
    expect(methods.acquireTokenSilent).not.toHaveBeenCalled();
  });

  it("rejects an empty scope set before making a token request", async () => {
    const { instance, methods } = client();
    await expect(getCurrentToken(instance, { scopes: [" ", ""] })).rejects.toThrow("delegated API scope");
    expect(methods.acquireTokenSilent).not.toHaveBeenCalled();
  });
});
