"use client";

import { useEffect, useState, type ReactNode } from "react";
import { EventType, InteractionStatus, InteractionType, type PublicClientApplication } from "@azure/msal-browser";
import { MsalProvider, useIsAuthenticated, useMsal } from "@azure/msal-react";
import UnauthorizedMessage from "@/components/UnauthorizedMessage";
import { getConfigurationErrors } from "./authConfig";
import { initializeMsal } from "./msal";

function AuthBoundary({ children }: { children: ReactNode }) {
  const { instance, inProgress } = useMsal();
  const authenticated = useIsAuthenticated();
  const [failed, setFailed] = useState(false);

  useEffect(() => {
    const callbackId = instance.addEventCallback((event) => {
      const interactive = event.interactionType === InteractionType.Redirect || event.interactionType === InteractionType.Popup;
      if (event.eventType === EventType.LOGIN_FAILURE || (interactive && event.eventType === EventType.ACQUIRE_TOKEN_FAILURE)) setFailed(true);
      if (event.eventType === EventType.LOGIN_START || event.eventType === EventType.LOGIN_SUCCESS ||
        (interactive && (event.eventType === EventType.ACQUIRE_TOKEN_START || event.eventType === EventType.ACQUIRE_TOKEN_SUCCESS))) setFailed(false);
    });
    return () => { if (callbackId) instance.removeEventCallback(callbackId); };
  }, [instance]);

  if (inProgress !== InteractionStatus.None) {
    return <p role="status" className="p-8 text-center">Completing authentication…</p>;
  }
  return (
    <>
      {failed && <p role="alert" className="p-4 text-center">Authentication or consent could not be completed. Please try again.</p>}
      {authenticated ? children : <UnauthorizedMessage />}
    </>
  );
}

export default function MyMsalProvider({ children }: { children: ReactNode }) {
  const [instance, setInstance] = useState<PublicClientApplication | null>(null);
  const [failed, setFailed] = useState(false);
  const errors = getConfigurationErrors();
  const configured = errors.length === 0;

  useEffect(() => {
    if (!configured) return;
    let mounted = true;
    initializeMsal().then((client) => {
      if (mounted) setInstance(client);
    }).catch(() => {
      if (mounted) setFailed(true);
    });
    return () => { mounted = false; };
  }, [configured]);

  if (!configured) {
    return (
      <section className="mx-auto max-w-xl rounded-2xl border border-slate-200 bg-white p-8 shadow-sm">
        <p className="text-sm font-semibold text-blue-700">Setup required</p>
        <h1 className="mt-2 text-2xl font-semibold text-slate-900">Connect your app registration</h1>
        <p className="mt-4 text-slate-600">Copy .env.example to .env.local, add your own public app settings, then restart the app.</p>
        <ul className="mt-4 list-disc space-y-2 pl-5 text-sm text-slate-600">
          {errors.map((error) => <li key={error}>{error}</li>)}
        </ul>
        <p className="mt-4 text-sm text-slate-600">The README explains registration, redirect URLs, and optional API scopes.</p>
      </section>
    );
  }
  if (failed) {
    return (
      <div role="alert" className="p-8 text-center">
        <p>Authentication could not start. Check your public app configuration and browser settings.</p>
        <button type="button" className="button button-primary mt-4" onClick={() => window.location.reload()}>Try again</button>
      </div>
    );
  }
  if (!instance) return <p role="status" className="p-8 text-center">Preparing authentication…</p>;
  return <MsalProvider instance={instance}><AuthBoundary>{children}</AuthBoundary></MsalProvider>;
}
