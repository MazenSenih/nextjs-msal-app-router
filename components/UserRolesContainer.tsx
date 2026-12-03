"use client";

import { useAccount } from "@azure/msal-react";
import type { ReactNode } from "react";
import { getUserClaims } from "@/msal/userHelper";

interface UserRolesContainerProps {
  allowedRoles: string[];
  mode?: "any" | "all";
  children?: ReactNode;
  fallback?: ReactNode;
}

/** Controls presentation only. The API must enforce authorization independently. */
export default function UserRolesContainer({
  allowedRoles,
  mode = "any",
  children,
  fallback = null,
}: UserRolesContainerProps) {
  const account = useAccount();
  const roles = account ? getUserClaims(account) : [];
  const requiredRoles = allowedRoles.filter((role) => role.trim().length > 0);
  const allowed = account !== null && requiredRoles.length > 0 && (
    mode === "all"
      ? requiredRoles.every((role) => roles.includes(role))
      : requiredRoles.some((role) => roles.includes(role))
  );

  return <>{allowed ? children : fallback}</>;
}
