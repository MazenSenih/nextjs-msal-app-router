"use client";

import type { AccountInfo } from "@azure/msal-browser";
import { graphConfig, userDataLoginRequest } from "./authConfig";
import { initializeMsal } from "./msal";

// Caller owns the object URL and must revoke it when the avatar changes/unmounts.
// A missing photo, denied consent, or offline Graph must not prevent sign-in.
export async function getUserPhotoAvatar(account?: AccountInfo, signal?: AbortSignal): Promise<string | null> {
  if (typeof window === "undefined") return null;
  try {
    const instance = await initializeMsal();
    const selectedAccount = account ?? instance.getActiveAccount();
    if (!selectedAccount || signal?.aborted) return null;
    const result = await instance.acquireTokenSilent({ ...userDataLoginRequest, account: selectedAccount });
    if (signal?.aborted) return null;
    const response = await fetch(`${graphConfig.graphMeEndpoint}/photos/48x48/$value`, {
      headers: { Authorization: `Bearer ${result.accessToken}` },
      cache: "no-store",
      signal,
    });
    if (!response.ok || !response.headers.get("content-type")?.startsWith("image/")) return null;
    const photo = await response.blob();
    if (!photo.size || signal?.aborted) return null;
    return URL.createObjectURL(photo);
  } catch {
    return null;
  }
}
