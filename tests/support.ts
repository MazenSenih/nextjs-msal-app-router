import type { AccountInfo } from "@azure/msal-browser";

export function account(id = "first"): AccountInfo {
  return {
    homeAccountId: `${id}.home`,
    localAccountId: id,
    tenantId: "unit-test-tenant",
    environment: "identity.example",
    username: `${id}@example.com`,
    name: "Example User",
  };
}

export function deferred<T>() {
  let resolve!: (value: T) => void;
  let reject!: (reason: unknown) => void;
  const promise = new Promise<T>((resolvePromise, rejectPromise) => {
    resolve = resolvePromise;
    reject = rejectPromise;
  });
  return { promise, resolve, reject };
}
