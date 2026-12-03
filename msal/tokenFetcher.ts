import { InteractionRequiredAuthError, type IPublicClientApplication } from "@azure/msal-browser";
import { API_SCOPE } from "./authConfig";
import { runInteractive } from "./interaction";

export interface TokenOptions {
  scopes?: string[];
  interaction?: "none" | "popup" | "redirect";
}

// Share concurrent requests only when account, resource scopes, and interaction
// policy match. Never reuse an API token for Graph or a different account.
const pending = new WeakMap<IPublicClientApplication, Map<string, Promise<string | null>>>();

export async function getCurrentToken(
  instance: IPublicClientApplication,
  { scopes = API_SCOPE ? [API_SCOPE] : [], interaction = "none" }: TokenOptions = {},
): Promise<string | null> {
  if (typeof window === "undefined") return null;
  await instance.initialize();
  const account = instance.getActiveAccount() ?? instance.getAllAccounts()[0];
  if (!account) return null;
  const normalizedScopes = [...new Set(scopes.map((scope) => scope.trim()).filter(Boolean))].sort();
  if (!normalizedScopes.length) throw new Error("Configure a delegated API scope before requesting an API token.");

  let requests = pending.get(instance);
  if (!requests) {
    requests = new Map();
    pending.set(instance, requests);
  }
  const key = JSON.stringify([account.homeAccountId, account.localAccountId, account.tenantId, normalizedScopes, interaction]);
  const existing = requests.get(key);
  if (existing) return existing;

  const request = { account, scopes: normalizedScopes };
  const promise = (async () => {
    try {
      return (await instance.acquireTokenSilent(request)).accessToken;
    } catch (error) {
      if (!(error instanceof InteractionRequiredAuthError) || interaction === "none") throw error;
      // Interaction must be explicitly requested by a button under MsalProvider.
      // Do not clear the account cache or turn network failures into login loops.
      return runInteractive(async () => {
        if (interaction === "redirect") {
          await instance.acquireTokenRedirect(request);
          return null;
        }
        return (await instance.acquireTokenPopup(request)).accessToken;
      });
    }
  })().finally(() => requests.delete(key));
  requests.set(key, promise);
  return promise;
}
