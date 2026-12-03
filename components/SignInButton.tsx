"use client";

import { InteractionStatus } from "@azure/msal-browser";
import { useMsal } from "@azure/msal-react";
import { useRef, useState } from "react";
import { handleLogin } from "@/msal/msal";

interface SignInButtonProps {
  className?: string;
  text?: string;
}

export const SignInButton = ({
  className = "button button-primary",
  text = "Sign in with Microsoft",
}: SignInButtonProps) => {
  const { inProgress } = useMsal();
  const requestInFlight = useRef(false);
  const [pending, setPending] = useState(false);
  const [error, setError] = useState(false);
  const busy = pending || inProgress !== InteractionStatus.None;

  async function signIn() {
    if (busy || requestInFlight.current) return;
    requestInFlight.current = true;
    setPending(true);
    setError(false);

    try {
      await handleLogin("redirect");
    } catch {
      setError(true);
    } finally {
      requestInFlight.current = false;
      setPending(false);
    }
  }

  return (
    <div className="button-group">
      <button type="button" className={className} disabled={busy} onClick={signIn}>
        {busy ? "Preparing sign-in…" : text}
      </button>
      {error ? <p className="inline-error" role="alert">Sign-in could not start. Please try again.</p> : null}
    </div>
  );
};
