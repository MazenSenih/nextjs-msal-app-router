"use client";

import { InteractionRequiredAuthError, InteractionStatus, type AccountInfo } from "@azure/msal-browser";
import { useAccount, useMsal } from "@azure/msal-react";
import Link from "next/link";
import { useRef, useState } from "react";
import { API_SCOPE } from "@/msal/authConfig";
import { getToken } from "@/msal/msal";

type TokenStatus = "idle" | "pending" | "success" | "interaction-required" | "error";

export default function GetTokenTestPage() {
  const account = useAccount();

  return <TokenCheck key={account?.homeAccountId ?? "signed-out"} account={account} />;
}

function TokenCheck({ account }: { account: AccountInfo | null }) {
  const { inProgress } = useMsal();
  const requestInFlight = useRef(false);
  const [status, setStatus] = useState<TokenStatus>("idle");
  const busy = status === "pending" || inProgress !== InteractionStatus.None;
  const configured = API_SCOPE.trim().length > 0;

  async function requestToken(interaction: "none" | "redirect" = "none") {
    if (busy || !account || !configured || requestInFlight.current) return;
    requestInFlight.current = true;
    setStatus("pending");

    try {
      const token = await getToken({ interaction });
      setStatus(token ? "success" : "error");
    } catch (error) {
      setStatus(error instanceof InteractionRequiredAuthError ? "interaction-required" : "error");
    } finally {
      requestInFlight.current = false;
    }
  }

  return (
    <>
      <Link href="/" className="back-link">← Back to examples</Link>
      <section className="page-heading">
        <span className="eyebrow">Example 02 · Access tokens</span>
        <h1>Request a token for your API.</h1>
        <p className="lede">Request an access token silently. If Microsoft needs your consent, you can choose to continue to sign-in.</p>
      </section>
      <section className="panel token-panel" aria-labelledby="token-check-title">
        <h2 id="token-check-title">Access-token check</h2>
        <p>The check confirms whether a token can be acquired for your configured API scope. It does not call your API.</p>
        {!configured ? <p className="notice">Set the sample&apos;s public API scope in your local configuration to enable this example.</p> : null}
        <div className="token-actions">
          <button
            type="button"
            className="button button-primary"
            disabled={busy || !configured || !account}
            onClick={() => requestToken()}
          >
            {status === "pending" ? "Requesting token…" : "Request access token"}
          </button>
          {status === "interaction-required" ? (
            <button type="button" className="button button-secondary" disabled={busy} onClick={() => requestToken("redirect")}>
              Continue with Microsoft
            </button>
          ) : null}
        </div>
        <div className="token-result" role="status" aria-live="polite" aria-atomic="true">
          {status === "idle" ? <p className="muted">Ready when you are. No token has been requested.</p> : null}
          {status === "pending" ? <p className="muted">Checking your Microsoft session…</p> : null}
          {status === "success" ? <p className="success-message">Token acquired. Your session can request an access token for this API.</p> : null}
          {status === "interaction-required" ? <p className="notice">Microsoft needs another sign-in step or your consent. Select “Continue with Microsoft” to proceed.</p> : null}
          {status === "error" ? <p className="inline-error">The token could not be acquired. Check your local configuration and API permissions, then try again.</p> : null}
        </div>
        <p className="caption">Access tokens are never displayed or logged by this sample.</p>
      </section>
    </>
  );
}
