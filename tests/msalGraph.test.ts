import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { getUserPhotoAvatar } from "@/msal/msalGraph";
import { account } from "./support";

const mocks = vi.hoisted(() => ({
  initializeMsal: vi.fn(),
  acquireTokenSilent: vi.fn(),
  getActiveAccount: vi.fn(),
  fetch: vi.fn(),
}));
vi.mock("@/msal/msal", () => ({ initializeMsal: mocks.initializeMsal }));
vi.mock("@/msal/authConfig", () => ({
  graphConfig: { graphMeEndpoint: "https://graph.example/me" },
  userDataLoginRequest: { scopes: ["User.Read"] },
}));

beforeEach(() => {
  vi.resetAllMocks();
  vi.stubGlobal("window", {});
  vi.stubGlobal("fetch", mocks.fetch);
  vi.spyOn(URL, "createObjectURL").mockReturnValue("blob:unit-test-avatar");
  mocks.initializeMsal.mockResolvedValue(mocks);
  mocks.getActiveAccount.mockReturnValue(account());
  mocks.acquireTokenSilent.mockResolvedValue({ accessToken: "unit-test-graph-token" });
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

describe("Graph profile photo", () => {
  it("requests a Graph token for the selected account and returns an object URL for an image", async () => {
    const selected = account("selected");
    mocks.fetch.mockResolvedValue(new Response(new Uint8Array([137, 80, 78, 71]), {
      headers: { "content-type": "image/png" },
    }));

    await expect(getUserPhotoAvatar(selected)).resolves.toBe("blob:unit-test-avatar");
    expect(mocks.acquireTokenSilent).toHaveBeenCalledWith({ account: selected, scopes: ["User.Read"] });
    expect(mocks.fetch).toHaveBeenCalledWith("https://graph.example/me/photos/48x48/$value", {
      headers: { Authorization: "Bearer unit-test-graph-token" }, cache: "no-store", signal: undefined,
    });
    expect(URL.createObjectURL).toHaveBeenCalledWith(expect.any(Blob));
  });

  it.each([
    { status: 404, contentType: "image/png", body: "missing" },
    { status: 200, contentType: "application/json", body: "{}" },
    { status: 200, contentType: "image/png", body: "" },
  ])("uses the avatar fallback for an unusable response: $status $contentType $body", async ({ status, contentType, body }) => {
    mocks.fetch.mockResolvedValue(new Response(body, { status, headers: { "content-type": contentType } }));
    await expect(getUserPhotoAvatar()).resolves.toBeNull();
    expect(URL.createObjectURL).not.toHaveBeenCalled();
  });

  it("uses the fallback when silent Graph consent fails without making a network request", async () => {
    mocks.acquireTokenSilent.mockRejectedValue(new Error("consent required"));
    await expect(getUserPhotoAvatar()).resolves.toBeNull();
    expect(mocks.fetch).not.toHaveBeenCalled();
  });

  it("stops before token acquisition when the request was cancelled", async () => {
    const controller = new AbortController();
    controller.abort();
    await expect(getUserPhotoAvatar(undefined, controller.signal)).resolves.toBeNull();
    expect(mocks.acquireTokenSilent).not.toHaveBeenCalled();
    expect(mocks.fetch).not.toHaveBeenCalled();
  });
});
