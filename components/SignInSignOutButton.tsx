"use client";

import { InteractionStatus } from "@azure/msal-browser";
import { useIsAuthenticated, useMsal } from "@azure/msal-react";
import { SignInButton } from "./SignInButton";
import SignOutButton from "./SignOutButton";

export default function SignInSignOutButton() {
  const { inProgress } = useMsal();
  const isAuthenticated = useIsAuthenticated();

  if (
    inProgress === InteractionStatus.Startup ||
    inProgress === InteractionStatus.HandleRedirect
  ) {
    return <span className="muted" role="status">Checking your session…</span>;
  }

  return isAuthenticated ? <SignOutButton /> : <SignInButton />;
}
