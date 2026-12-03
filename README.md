# Next.js MSAL App Router

A small Microsoft Entra ID authentication sample by Mazen Alsenih. It runs **Next.js 16.5, React 19.3, MSAL Browser 4.30, and MSAL React 3.0**. It demonstrates browser sign-in, silent token acquisition, optional interactive consent, app-role UI, and a Microsoft Graph profile photo.

The authentication lifecycle has been updated from a larger application and reduced to a standalone sample. No application-specific endpoints, tenant settings, credentials, or business data are included. MSAL stays on the compatible Browser 4 / React 3 pair; this is not an MSAL Browser 5 migration.

## Repository name

Formerly **MsalWithNextJs14**. The existing repository was renamed to [nextjs-msal-app-router](https://github.com/MazenSenih/nextjs-msal-app-router), preserving its stars, forks, and history. The name now stays useful across framework upgrades.

GitHub redirects the old repository URL. Existing clones can update their remote with:

```sh
git remote set-url origin https://github.com/MazenSenih/nextjs-msal-app-router.git
```

## Run locally

Use Node.js 22.12+ on the 22 LTS line, 24 LTS, or 26+ (`.nvmrc` selects 22).

```sh
npm ci
cp .env.example .env.local
# Fill in your own public app registration settings in .env.local.
npm run dev
```

Open <http://localhost:3000>. Without valid configuration, the app shows a setup screen and does not attempt authentication. Restart the dev server after changing environment settings. `NEXT_PUBLIC_*` values are included in browser bundles at build time; rebuild after changing them in a deployed environment.

## Microsoft Entra setup

1. Register an application in [Microsoft Entra](https://entra.microsoft.com/) for accounts in your directory.
2. Add a **Single-page application (SPA)** platform with redirect URI `http://localhost:3000/`. Add your exact production origin with a trailing `/` before deployment. Both sign-in and sign-out return to the current origin's root; register each origin you use. This sample assumes deployment at the origin root, without a Next.js `basePath`.
3. Set the application (client) ID and directory (tenant) ID in `.env.local` using the blank template below. Do not create a client secret for this browser application. MSAL uses authorization code flow with PKCE.
4. Add Microsoft Graph's delegated `User.Read` permission. Grant consent as required by your tenant. The app uses it only for the signed-in user's photo and falls back to initials if a photo or consent is unavailable.
5. Optionally expose a delegated scope on your backend API and grant this SPA permission to it. Put that one scope in `NEXT_PUBLIC_MSAL_API_SCOPE` to enable the custom API token demo.
6. Optionally define an app role on the SPA registration and assign it to your user/group through Enterprise applications. Set its exact **value** in `NEXT_PUBLIC_USER_CLAIMS_ADMIN`. The sample defaults to `Sample.Admin`; sign in again after changing assignments so the ID token contains updated roles.

```dotenv
NEXT_PUBLIC_MSAL_CLIENT_ID=
NEXT_PUBLIC_MSAL_TENANT_ID=
NEXT_PUBLIC_MSAL_API_SCOPE=
NEXT_PUBLIC_USER_CLAIMS_ADMIN=
```

All four settings are public browser configuration. Keep `.env.local` private; only the blank `.env.example` is tracked. Never put passwords, client secrets, API keys, or access tokens in a `NEXT_PUBLIC_*` variable. No configuration is loaded from the old `msal/authConfig.js` file.

## How the sample works

- `msal/authConfig.ts` validates public settings and constructs configuration in the browser. The cache uses session storage.
- `msal/msal.ts` creates one browser instance and shares its initialization promise, including concurrent and Strict Mode calls. It selects a cached account only if there is no active account, then updates the selection on login success.
- `msal/MyMsalProvider.tsx` waits for initialization. `MsalProvider` owns redirect processing; children appear after authentication settles. Loading, setup, and authentication failures have explicit UI.
- `msal/tokenFetcher.ts` shares matching concurrent token requests by account, scopes, and interaction policy. Requests are silent by default. Only `InteractionRequiredAuthError` can trigger explicitly requested popup/redirect consent. Network and configuration errors remain errors; account caches are never cleared to recover a token.
- `components/UserRolesContainer.tsx` renders for **any** listed role by default; `mode="all"` requires every listed role. An empty list denies access. MSAL account hooks keep role checks and avatar state reactive.
- `msal/msalGraph.ts` requests a separate Graph token, validates photo responses, and supports cancellation. The avatar component revokes its object URLs.

Existing example routes remain `/`, `/adminonlypage`, and `/gettokentest`. The token page requires a button click and reports whether acquisition succeeded; it never renders or logs token values. Sign-in and sign-out buttons use redirects by default. The helpers also support popup mode.

### Calling your own API

Call the helper from a client component beneath `MyMsalProvider`, after `useMsal().inProgress === InteractionStatus.None`. Do not invoke interactive authentication from a Server Component, server action, background initializer, or API route.

```ts
import { getToken } from "@/msal/msal";

// A client event handler, after MSAL has settled:
const token = await getToken(); // Uses NEXT_PUBLIC_MSAL_API_SCOPE, silently.
if (!token) return; // No signed-in account.

// Send only to the API for which this token was issued.
const response = await fetch("https://api.example.com/resource", {
  headers: { Authorization: `Bearer ${token}` },
});
if (!response.ok) throw new Error("API request failed.");
```

If silent acquisition throws `InteractionRequiredAuthError`, show a consent button. Its click handler may call `getToken({ interaction: "redirect" })` or `getToken({ interaction: "popup" })`. Wait until MSAL is idle before starting another interaction. Redirect consent leaves the page; request the token again after returning. Requests for a different resource can pass `scopes`, but do not combine Graph and custom API scopes in one token request.

## Authorization boundary

These client components control UI visibility. They do **not** secure server-rendered children, routes, server actions, or APIs. Never fetch or embed sensitive data in a Server Component merely because it sits inside `MyMsalProvider` or a role wrapper: its output can be sent to the browser independently of that wrapper.

A protected backend must validate the access token's signature, issuer, audience, expiry, and required scopes or roles. This sample has no backend session or server authorization implementation. Its pages contain only public demonstration content. Use a Graph token only for Graph, and an API token only for its intended API. Do not log either token or raw authentication results.

## Verification

```sh
npm run lint
npm run typecheck
npm test
npm run build
npm start
```

Next.js 16 uses Turbopack by default. In restricted environments that block its CSS worker from opening a local port, use `npm run build -- --webpack` (or `npm run dev -- --webpack`).

Automated regression tests use mock accounts and mock MSAL requests. They exercise initialization, concurrent token requests, failure recovery, and consent policies without contacting a tenant. A successful build without `.env.local` verifies the setup screen; it does not prove a real tenant sign-in works.

For a live integration check with your own app registration:

1. Sign in, refresh, navigate between all three routes, and sign out.
2. Check both an assigned and an unassigned app role.
3. Request an API token, grant consent if prompted, and repeat the request after returning.
4. Check initials fallback when Graph has no photo or is unavailable.
5. Inspect the console: there should be no token, account, or raw authentication-result logging.

## References

- [Next.js 16 migration guide](https://nextjs.org/docs/app/guides/upgrading/version-16)
- [MSAL React initialization and usage](https://learn.microsoft.com/en-us/entra/msal/javascript/react/getting-started)
- [MSAL React redirect handling](https://learn.microsoft.com/en-us/entra/msal/javascript/react/faq)
- [MSAL Browser errors and interaction sequencing](https://learn.microsoft.com/en-us/entra/msal/javascript/browser/errors)
- [MSAL Browser 3 to 4 migration](https://learn.microsoft.com/en-us/entra/msal/javascript/browser/v3-migration)

[MIT license](LICENSE).
