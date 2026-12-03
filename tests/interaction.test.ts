import { describe, expect, it, vi } from "vitest";
import { runInteractive } from "@/msal/interaction";
import { deferred } from "./support";

describe("shared interactive authentication lock", () => {
  it("prevents overlapping flows and allows another flow when the first finishes", async () => {
    const result = deferred<string>();
    const first = runInteractive(() => result.promise);
    const competingAction = vi.fn();
    await expect(runInteractive(competingAction)).rejects.toThrow("already in progress");
    expect(competingAction).not.toHaveBeenCalled();

    result.resolve("signed in");
    await expect(first).resolves.toBe("signed in");
    await expect(runInteractive(async () => "signed out")).resolves.toBe("signed out");
  });

  it("releases the lock when an interactive action fails", async () => {
    const failure = new Error("user cancelled");
    await expect(runInteractive(async () => { throw failure; })).rejects.toBe(failure);
    await expect(runInteractive(async () => "retry succeeded")).resolves.toBe("retry succeeded");
  });
});
