import { BrowserCacheLocation, type Configuration } from "@azure/msal-browser";

// Only public SPA settings belong here. Never use a client secret in a browser app.
const clientId = process.env.NEXT_PUBLIC_MSAL_CLIENT_ID?.trim() ?? "";
const tenantId = process.env.NEXT_PUBLIC_MSAL_TENANT_ID?.trim() ?? "";
export const API_SCOPE = process.env.NEXT_PUBLIC_MSAL_API_SCOPE?.trim() ?? "";
export const ADMIN_ROLE = process.env.NEXT_PUBLIC_USER_CLAIMS_ADMIN?.trim() || "Sample.Admin";

export function getConfigurationErrors(): string[] {
  const errors: string[] = [];
  const guid = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
  if (!guid.test(clientId)) errors.push("Set NEXT_PUBLIC_MSAL_CLIENT_ID to your application (client) ID.");
  if (!guid.test(tenantId)) errors.push("Set NEXT_PUBLIC_MSAL_TENANT_ID to your directory (tenant) ID.");
  return errors;
}

export function createMsalConfig(origin: string): Configuration {
  if (getConfigurationErrors().length) throw new Error("MSAL public configuration is incomplete.");
  return {
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
      redirectUri: `${origin}/`,
      postLogoutRedirectUri: `${origin}/`,
      navigateToLoginRequestUrl: true,
    },
    cache: { cacheLocation: BrowserCacheLocation.SessionStorage },
    system: { loggerOptions: { piiLoggingEnabled: false, loggerCallback: () => {} } },
  };
}

// Graph and your custom API are separate resources and need separate tokens.
export const loginRequest = { scopes: ["openid", "profile", "User.Read"] };
export const userDataLoginRequest = { scopes: ["User.Read"] };
export const graphConfig = { graphMeEndpoint: "https://graph.microsoft.com/v1.0/me" };
