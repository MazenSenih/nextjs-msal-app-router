import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { beforeEach, describe, expect, it, vi } from "vitest";
import UserRolesContainer from "@/components/UserRolesContainer";
import { account } from "./support";

const mocks = vi.hoisted(() => ({ useAccount: vi.fn() }));
vi.mock("@azure/msal-react", () => ({ useAccount: mocks.useAccount }));
// Claims come from the supplied account; no browser client is needed to render.
vi.mock("@/msal/msal", () => ({ getMsalInstance: vi.fn() }));

beforeEach(() => {
  mocks.useAccount.mockReturnValue({ ...account(), idTokenClaims: { roles: ["Reader", "Editor"] } });
});

function renderRoles(allowedRoles: string[], mode?: "any" | "all") {
  return renderToStaticMarkup(createElement(UserRolesContainer, {
    allowedRoles,
    mode,
    fallback: "Access unavailable",
  }, "Protected content"));
}

describe("UserRolesContainer", () => {
  it("allows any matching role by default regardless of required-role order", () => {
    expect(renderRoles(["Admin", "Reader"])).toBe("Protected content");
    expect(renderRoles(["Reader", "Admin"])).toBe("Protected content");
    expect(renderRoles(["Admin"])).toBe("Access unavailable");
  });

  it("requires every role in all mode regardless of role order", () => {
    expect(renderRoles(["Reader", "Editor"], "all")).toBe("Protected content");
    expect(renderRoles(["Editor", "Reader"], "all")).toBe("Protected content");
    expect(renderRoles(["Reader", "Admin"], "all")).toBe("Access unavailable");
  });

  it.each(["any", "all"] as const)("denies empty and blank role requirements in %s mode", (mode) => {
    expect(renderRoles([], mode)).toBe("Access unavailable");
    expect(renderRoles(["", "  "], mode)).toBe("Access unavailable");
  });

  it("denies signed-out accounts and accounts with no app roles", () => {
    mocks.useAccount.mockReturnValue(null);
    expect(renderRoles(["Reader"])).toBe("Access unavailable");
    mocks.useAccount.mockReturnValue(account());
    expect(renderRoles(["Reader"])).toBe("Access unavailable");
  });
});
