"use client";

import { EventType, PublicClientApplication, type AuthenticationResult } from "@azure/msal-browser";
import { createMsalConfig, loginRequest } from "./authConfig";
import { getCurrentToken, type TokenOptions } from "./tokenFetcher";
import { runInteractive } from "./interaction";

let instance: PublicClientApplication | undefined;
let initialization: Promise<PublicClientApplication> | undefined;

export function getMsalInstance(): PublicClientApplication {
  if (typeof window === "undefined") throw new Error("MSAL is only available in the browser.");
  instance ??= new PublicClientApplication(createMsalConfig(window.location.origin));
  return instance;
}

export function initializeMsal(): Promise<PublicClientApplication> {
  if (initialization) return initialization;
  const client = getMsalInstance();
  initialization = client.initialize().then(() => {
    // Register once for the lifetime of this browser instance, including Strict Mode.
    client.addEventCallback((event) => {
      if (event.eventType === EventType.LOGIN_SUCCESS && event.payload) {
        client.setActiveAccount((event.payload as AuthenticationResult).account);
      }
    });
    if (!client.getActiveAccount()) {
      client.setActiveAccount(client.getAllAccounts()[0] ?? null);
    }
    // MsalProvider owns handleRedirectPromise and its interaction state.
    return client;
  }).catch((error: unknown) => {
    initialization = undefined;
    throw error;
  });
  return initialization;
}

// Call after the provider has settled (InteractionStatus.None).
export async function getToken(options?: TokenOptions): Promise<string | null> {
  if (typeof window === "undefined") return null;
  return getCurrentToken(await initializeMsal(), options);
}

export async function handleLogin(loginType: "popup" | "redirect" = "redirect"): Promise<void> {
  const client = await initializeMsal();
  await runInteractive(async () => {
    if (loginType === "popup") {
      const result = await client.loginPopup(loginRequest);
      client.setActiveAccount(result.account);
    } else {
      await client.loginRedirect(loginRequest);
    }
  });
}

export async function handleLogout(logoutType: "popup" | "redirect" = "redirect"): Promise<void> {
  const client = await initializeMsal();
  const request = { account: client.getActiveAccount() };
  await runInteractive(async () => {
    if (logoutType === "popup") await client.logoutPopup(request);
    else await client.logoutRedirect(request);
  });
}
