import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { account, deferred } from "./support";

const mocks = vi.hoisted(() => ({
  construct: vi.fn(),
  createMsalConfig: vi.fn(),
  client: {
    initialize: vi.fn(),
    addEventCallback: vi.fn(),
    getActiveAccount: vi.fn(),
    getAllAccounts: vi.fn(),
    setActiveAccount: vi.fn(),
  },
}));

vi.mock("@azure/msal-browser", async (importOriginal) => ({
  ...await importOriginal<typeof import("@azure/msal-browser")>(),
  PublicClientApplication: mocks.construct,
}));
vi.mock("@/msal/authConfig", () => ({
  createMsalConfig: mocks.createMsalConfig,
  loginRequest: { scopes: ["openid"] },
  API_SCOPE: "api://unit-test/access",
}));

beforeEach(() => {
  vi.resetModules();
  vi.resetAllMocks();
  vi.stubGlobal("window", { location: { origin: "https://app.example" } });
  mocks.construct.mockImplementation(function () { return mocks.client; });
  mocks.createMsalConfig.mockReturnValue({ auth: { clientId: "unit-test-client" } });
  mocks.client.initialize.mockResolvedValue(undefined);
  mocks.client.getActiveAccount.mockReturnValue(null);
  mocks.client.getAllAccounts.mockReturnValue([]);
});
afterEach(() => vi.unstubAllGlobals());

describe("MSAL initialization", () => {
  it("constructs the browser client lazily and shares concurrent initialization", async () => {
    const initializing = deferred<void>();
    mocks.client.initialize.mockReturnValue(initializing.promise);
    const { initializeMsal } = await import("@/msal/msal");
    expect(mocks.construct).not.toHaveBeenCalled();

    const first = initializeMsal();
    const second = initializeMsal();
    expect(first).toBe(second);
    expect(mocks.construct).toHaveBeenCalledOnce();
    expect(mocks.createMsalConfig).toHaveBeenCalledWith("https://app.example");
    expect(mocks.client.initialize).toHaveBeenCalledOnce();

    initializing.resolve(undefined);
    await expect(first).resolves.toBe(mocks.client);
    await initializeMsal();
    expect(mocks.client.initialize).toHaveBeenCalledOnce();
    expect(mocks.client.addEventCallback).toHaveBeenCalledOnce();
  });

  it("retries failed initialization on the same client", async () => {
    const failure = new Error("initialization failed");
    mocks.client.initialize.mockRejectedValueOnce(failure);
    const { initializeMsal } = await import("@/msal/msal");

    await expect(initializeMsal()).rejects.toBe(failure);
    expect(mocks.client.addEventCallback).not.toHaveBeenCalled();
    await expect(initializeMsal()).resolves.toBe(mocks.client);
    expect(mocks.construct).toHaveBeenCalledOnce();
    expect(mocks.client.initialize).toHaveBeenCalledTimes(2);
    expect(mocks.client.addEventCallback).toHaveBeenCalledOnce();
  });

  it("restores a cached account and activates the account from a login success event", async () => {
    const cached = account();
    mocks.client.getAllAccounts.mockReturnValue([cached]);
    const { initializeMsal } = await import("@/msal/msal");
    const { EventType } = await import("@azure/msal-browser");
    await initializeMsal();
    expect(mocks.client.setActiveAccount).toHaveBeenCalledWith(cached);

    const callback = mocks.client.addEventCallback.mock.calls[0][0];
    const signedIn = account("second");
    callback({ eventType: EventType.LOGIN_SUCCESS, payload: { account: signedIn } });
    expect(mocks.client.setActiveAccount).toHaveBeenLastCalledWith(signedIn);
  });

  it("does not construct a client when imported on the server", async () => {
    vi.stubGlobal("window", undefined);
    const { getMsalInstance, getToken } = await import("@/msal/msal");
    await expect(getToken()).resolves.toBeNull();
    expect(getMsalInstance).toThrow("only available in the browser");
    expect(mocks.construct).not.toHaveBeenCalled();
  });
});
