"use client";

import { InteractionStatus } from "@azure/msal-browser";
import { useMsal } from "@azure/msal-react";
import { useRef, useState } from "react";
import { handleLogout } from "@/msal/msal";

interface SignOutButtonProps {
  className?: string;
  text?: string;
}

export default function SignOutButton({
  className = "button button-secondary",
  text = "Sign out",
}: SignOutButtonProps) {
  const { inProgress } = useMsal();
  const requestInFlight = useRef(false);
  const [pending, setPending] = useState(false);
  const [error, setError] = useState(false);
  const busy = pending || inProgress !== InteractionStatus.None;

  async function signOut() {
    if (busy || requestInFlight.current) return;
    requestInFlight.current = true;
    setPending(true);
    setError(false);

    try {
      await handleLogout("redirect");
    } catch {
      setError(true);
    } finally {
      requestInFlight.current = false;
      setPending(false);
    }
  }

  return (
    <div className="button-group">
      <button type="button" className={className} disabled={busy} onClick={signOut}>
        {busy ? "Please wait…" : text}
      </button>
      {error ? <p className="inline-error" role="alert">Sign-out could not complete. Please try again.</p> : null}
    </div>
  );
}
