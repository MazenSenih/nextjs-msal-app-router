"use client";

import type { AccountInfo } from "@azure/msal-browser";
import { getMsalInstance } from "./msal";

export function getLoggedInUser(): AccountInfo | null {
  if (typeof window === "undefined") return null;
  return getMsalInstance().getActiveAccount();
}

export function getUserClaims(account?: AccountInfo | null): string[] {
  const roles = (account === undefined ? getLoggedInUser() : account)?.idTokenClaims?.roles;
  return Array.isArray(roles) ? roles.filter((role): role is string => typeof role === "string") : [];
}

export function isUserAllowed(requiredRole: string, account?: AccountInfo | null, claims?: string[] | null): boolean {
  return Boolean(requiredRole) && (claims ?? getUserClaims(account)).includes(requiredRole);
}

export function extractInitials(name: string | null | undefined): string {
  return (name?.split("@")[0] ?? "")
    .split(/[\s,._-]+/)
    .filter((part) => part && part.toLowerCase() !== "ext")
    .slice(0, 2)
    .map((part) => Array.from(part)[0])
    .join("")
    .toUpperCase();
}
