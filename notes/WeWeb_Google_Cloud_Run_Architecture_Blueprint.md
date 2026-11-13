# Project Implementation Blueprint: WeWeb + Google Cloud Run

This blueprint describes a low-code customer-facing web app built in **WeWeb**, backed by **Node.js services on Google Cloud Run**. It adapts the existing Apps Script finance application toward a multi-user service while keeping the frontend visual and avoiding a React app written from scratch.

## 1. Architecture overview

WeWeb is the visual UI and workflow builder. It calls the backend over HTTPS; it must not call Google APIs using a client secret or store Google refresh tokens. Cloud Run owns authentication callbacks, authorization checks, finance logic, and Google API calls.

```text
┌──────────────────── WeWeb ─────────────────────┐
│ Visual pages, workflows, API requests          │
│ Sign-in / consent entry point                   │
└──────────────────────┬─────────────────────────┘
                       │ HTTPS + app session
                       ▼
┌──────────────────── Google Cloud ─────────────────────────────┐
│ Cloud Run (Node.js API)                                        │
│  ├── App sign-in and Google OAuth callback                     │
│  ├── Finance and Plaid business logic                          │
│  ├── Google Sheets / Gmail API clients                         │
│  └── User and tenant authorization                             │
│       │                │                    │                   │
│       ▼                ▼                    ▼                   │
│ Secret Manager   Firestore or Cloud SQL   Cloud KMS             │
│ app credentials  user/app data + encrypted refresh tokens      │
│                                                                │
│ Cloud Scheduler ──► authenticated Cloud Run job / endpoint     │
└────────────────────────────────────────────────────────────────┘
```

The browser starts Google authorization through the backend. Google redirects to a callback hosted by Cloud Run. The backend validates the callback, exchanges the code, stores any refresh token securely, and establishes an application session. The WeWeb app then calls authenticated API endpoints.

## 2. Services and responsibilities

| Component | Suggested service | Responsibility |
|---|---|---|
| Visual frontend | WeWeb | Build pages, forms, dashboards, and workflows visually; call the backend API. |
| API and OAuth callback | Cloud Run, Node.js | Verify app sessions, enforce per-user access, perform finance logic, and call Google APIs. |
| User data and tokens | Firestore or Cloud SQL | Store application records and encrypted per-user Google refresh tokens. Choose one database based on data model and query needs. |
| Key management | Secret Manager + Cloud KMS | Secret Manager holds service credentials; KMS can protect encryption keys used for user tokens. Do not treat one shared secret as a substitute for securely storing per-user tokens. |
| Scheduled tasks | Cloud Scheduler + Cloud Run | Replace Apps Script time-driven triggers for recurring syncs and emails. Authenticate Scheduler-to-service calls. |
| Container images | Artifact Registry | Store versioned backend images for Cloud Run deployments. |
| CI/CD | GitHub Actions with Workload Identity Federation | Test, build, and deploy backend changes without a long-lived service-account JSON key. |
| Google APIs | Sheets API, Gmail API; Drive API only if needed | Read/write the user's authorized spreadsheets and send mail as the user. |

Cloud Run has a usage-based free allowance, not a guarantee that the complete system will always cost $0. Database, logging, networking, scheduled jobs, frontend publishing, and OAuth verification can have separate limits or charges. Check the current provider pricing before launch.

## 3. Repository and versioning

Keep the backend source in Git and use Git tags/releases to identify the exact backend revision deployed. If WeWeb's plan and current product support exporting the generated frontend, commit exported snapshots into the same repository so a release tag can identify a matching UI and backend.

```text
ai-budgetpacer/
├── frontend/
│   └── weweb-export/          # Optional exported build artifact/source; plan-dependent
├── backend/
│   ├── src/
│   │   ├── index.js           # Cloud Run HTTP entry point
│   │   ├── routes/
│   │   ├── services/
│   │   └── google/
│   ├── test/
│   ├── Dockerfile
│   ├── package.json
│   └── package-lock.json
├── infrastructure/            # Optional deployment/configuration definitions
└── notes/
```

Do not assume that exporting WeWeb code creates a fully round-trippable Git workflow: changes made to exported source may not flow back into the visual editor. Confirm WeWeb's current export, Git integration, hosting, and custom-domain features and plan requirements before choosing the release process. If export is unavailable or unsuitable, version backend code and maintain frontend release notes/version identifiers in WeWeb.

Use immutable backend image tags such as the Git commit SHA, and create a Git tag (for example, `v1.2.0`) only after validating the release. Frontend and backend can deploy independently; if coordinated, deploy backward-compatible API changes first, then the frontend.

## 4. Google sign-in and delegated Google access

### One user-facing flow

The app can present one **Continue with Google** entry point and request OpenID Connect sign-in plus the specific Sheets/Gmail permissions required. This combines authentication and consent in one user journey, but Google may display an additional consent screen. If the user later enables a feature needing new scopes, request those scopes at that point rather than asking everyone for broad permissions at signup.

This flow is not created automatically by Cloud Run or the Google Cloud Console. You must implement the routes and storage in your Node.js service (using Google's OAuth library and a session library/store where appropriate); Cloud Run only runs the code you deploy.

1. The user selects **Continue with Google** in WeWeb.
2. The browser navigates to a Cloud Run route such as `/auth/google`. You implement this route to generate a cryptographically random, one-time `state` (and OIDC `nonce`), save the expected values temporarily in a server-side session/store, and redirect the browser to Google's authorization URL. An OAuth library can build the URL, but your code must initiate the redirect and retain the values for validation.
3. The authorization URL requests `openid`, `email`, `profile`, and the minimum required API scopes.
4. For continued backend access after the user leaves, request offline access (`access_type=offline`). Store and protect the refresh token server-side. Do not force `prompt=consent` on every login; use it only when needed to obtain consent or recover a missing refresh token.
5. Google redirects the browser to the registered Cloud Run callback URL with an authorization code and the returned `state`. You implement this callback handler to compare the returned state with the saved value, then use the OAuth library to send a server-to-server token-exchange request to Google. The handler verifies the ID token, associates the Google subject ID with the app user, and securely stores any refresh token.
6. Your backend creates an application session (for example, a random session ID persisted in a session store), sends it to the browser in a secure, `HttpOnly` `Set-Cookie` response header, and redirects the user back to WeWeb. Neither Cloud Run nor Google creates this application session for you: you must implement/configure session creation, persistence, cookie settings, expiration, and logout/revocation. Prefer custom frontend and API domains under the same site to avoid cross-site cookie restrictions; configure the cookie's `SameSite` policy appropriately. Protect state-changing cookie-authenticated endpoints against CSRF. An alternative is a short-lived app access token held only as long as needed; never expose a Google refresh token to WeWeb.
7. When WeWeb calls the API, Cloud Run authenticates the app session and checks that requested records belong to that user. The backend refreshes Google access tokens when necessary. If refresh fails because access was revoked or invalidated, mark the Google connection as needing authorization and send the user through consent again.

Google sign-in identifies the user; Google API scopes authorize data access. They can be requested in one OAuth authorization flow, but they are distinct permissions and should be clearly explained to users.

### OpenID Connect/OAuth setup references

OpenID Connect (OIDC) adds authentication to OAuth 2.0: OIDC establishes who signed in, while OAuth scopes grant access to APIs such as Sheets and Gmail. The same Google authorization request can include both identity scopes (`openid email profile`) and the required API scopes.

Use these official guides when configuring and implementing the flow:

- [Google OAuth 2.0 for web server applications](https://developers.google.com/identity/protocols/oauth2/web-server) — create credentials, configure redirect URIs, and implement the server-side authorization-code flow.
- [OpenID Connect with Google](https://developers.google.com/identity/openid-connect/openid-connect) — request and validate identity claims and ID tokens.
- [Configure the Google OAuth consent screen and scopes](https://developers.google.com/workspace/guides/configure-oauth-consent) — set app branding, audience, and requested scopes in Google Cloud Console.
- [Gmail API authorization scopes](https://developers.google.com/workspace/gmail/api/auth/scopes) — choose Gmail permissions.
- [Sheets API authorization scopes](https://developers.google.com/workspace/sheets/api/scopes) — choose spreadsheet/Drive permissions.

### Scopes and review

Ask only for the scopes that support implemented features. For example:

| Need | Scope to evaluate |
|---|---|
| Identify user | `openid email profile` |
| Read/write only Drive files the app uses | `https://www.googleapis.com/auth/drive.file` (often a narrower choice for selected spreadsheets) |
| Read/write all spreadsheets | `https://www.googleapis.com/auth/spreadsheets` (sensitive; broad access) |
| Send email as the user | `https://www.googleapis.com/auth/gmail.send` (sensitive) |

The exact scope depends on the APIs and file-selection UX. Do not request all-Drive access or full Gmail access if the app only needs to edit selected spreadsheet files and send email. Public production apps may need OAuth brand/scope verification; restricted scopes can require additional review and a security assessment. Review Google's current policies before launch.

## 5. Google Cloud setup

1. Create or select a Google Cloud project and configure billing. Enable **Cloud Run**, **Artifact Registry**, **Cloud Build** if used, **Cloud Scheduler**, **Secret Manager**, **Cloud KMS** if used, and the required APIs (**Google Sheets API**, **Gmail API**, and Drive API only if required).
2. Configure the OAuth consent screen: app name, support contact, audience, authorized domains, privacy policy, terms, and requested scopes. Start in testing with test users; publish and submit verification as required for external users.
3. Create an OAuth client of type **Web application**. Add the exact Cloud Run OAuth callback URL to authorized redirect URIs and the published WeWeb origin to authorized JavaScript origins only if the implementation uses browser-origin OAuth requests. Keep the client secret in Secret Manager.
4. Deploy the Node.js API to Cloud Run using a dedicated runtime service account with least-privilege access to required GCP services. Configure the service for public HTTPS reachability if external users need to reach it, but require application-level authentication and authorization on protected routes. Public reachability is not user authentication.
5. Configure CORS for only the published WeWeb origin(s), cookie credentials if using a session cookie, and secure session-cookie settings. Prefer same-site custom domains for the frontend and API; cross-site cookies may be blocked by browser privacy controls. Do not use wildcard origins with credentialed requests.
6. Create a database and define tenant/user ownership for every user-specific row. Encrypt stored refresh tokens with a managed key (for example, envelope encryption using Cloud KMS), restrict access, and define retention/deletion behavior.
7. Configure GitHub Actions using Workload Identity Federation to deploy to GCP without saving a service-account private key in GitHub. Store only non-secret configuration as variables; keep application secrets in Secret Manager.
8. Configure Cloud Scheduler for recurring per-user sync/email work. Use a secured endpoint or Cloud Run Jobs and ensure retries are idempotent.

## 6. Node.js service outline

The example below shows the HTTP shape only; production code still needs OAuth state/nonce validation, session management, input validation, rate limiting, and structured error handling.

```javascript
const express = require('express');

const app = express();
app.use(express.json());

app.get('/health', (_req, res) => {
  res.status(200).json({ status: 'ok' });
});

app.get('/api/v1/profile', requireAppSession, async (req, res) => {
  const profile = await getProfileForUser(req.user.id);
  res.json(profile);
});

app.get('/api/v1/spreadsheets/:spreadsheetId/summary',
  requireAppSession,
  async (req, res) => {
    const summary = await getAuthorizedSpreadsheetSummary(
      req.user.id,
      req.params.spreadsheetId
    );
    res.json(summary);
  }
);

const port = process.env.PORT || 8080;
app.listen(port, () => {
  console.log(`API listening on port ${port}`);
});
```

The OAuth routes (`/auth/google` and `/auth/google/callback`) should use Google's maintained Node.js client library. Do not copy tokens or client secrets into frontend variables, WeWeb workflows, source maps, or browser storage. The health endpoint should not expose secrets, user data, or operational details.

## 7. Migration from Apps Script

The current Apps Script implementation uses Google-specific services and triggers. Moving it to Node.js is a migration, not just renaming `.gs` files.

| Current responsibility | Node.js / GCP destination |
|---|---|
| Spreadsheet access through `SpreadsheetApp` | Sheets API using the signed-in user's delegated OAuth credentials; define per-user spreadsheet IDs and ownership. |
| Email through `MailApp` or `GmailApp` | Gmail API with the user's delegated `gmail.send` scope, if emails must come from that user's account. |
| Apps Script Properties | Secret Manager for service-wide secrets; database for per-user settings and OAuth tokens. |
| Time-driven Apps Script triggers | Cloud Scheduler invoking authenticated Cloud Run endpoints or Cloud Run Jobs. |
| Plaid and Groq calls | Node.js service modules, with API keys in Secret Manager; preserve existing timeout, retry, and quota handling. |
| Spreadsheet menus, dropdowns, and edit triggers | WeWeb pages/workflows and authenticated API actions; reimplement the category assignment and override UX. |
| Spreadsheet as application state/source of truth | Decide explicitly whether users' Sheets remain the source of truth or whether data moves to a database. Avoid mixing both without clear ownership and sync rules. |

Migrate one bounded capability at a time (for example, sign-in and profile, then spreadsheet read, then write, then email). Preserve idempotency for Plaid syncs and scheduled jobs, and test with dedicated non-production Google accounts and spreadsheets.

## 8. Security and reliability checklist

- [ ] Google OAuth client secret and Plaid/Groq credentials are stored in Secret Manager, never in Git or the browser.
- [ ] OAuth uses random, one-time `state`; OIDC uses and verifies `nonce`; callback URLs are exact and HTTPS in production.
- [ ] ID tokens are validated server-side; sessions are revocable and protected; cookie-authenticated writes have CSRF defenses.
- [ ] Google refresh tokens are encrypted at rest, accessible only to the backend, and deleted when a user disconnects or deletes their account.
- [ ] Every API endpoint checks authenticated user and resource ownership; knowing a spreadsheet ID is not authorization.
- [ ] OAuth asks for the minimum viable scopes, consent copy is clear, and verification/assessment obligations are addressed before public launch.
- [ ] WeWeb calls only the backend API for privileged operations; CORS is restricted to the real app origin.
- [ ] Retries are bounded and idempotent; Google API quotas and 429 errors use backoff.
- [ ] Logs exclude access tokens, refresh tokens, spreadsheet contents, and sensitive email data.
- [ ] Scheduler invocations are authenticated and duplicate executions are safe.
- [ ] WeWeb production hosting/export and end-user authentication costs/limits are confirmed against the current plan; these are separate from WeWeb builder seats and Cloud Run pricing.
- [ ] Release tags identify the backend revision and, where available, the corresponding exported frontend revision.

## 9. Official documentation

- [WeWeb documentation](https://docs.weweb.io/)
- [WeWeb pricing](https://www.weweb.io/pricing) — confirm current publishing, hosting, export, and collaboration plan limits.
- [Google OAuth 2.0 for web server applications](https://developers.google.com/identity/protocols/oauth2/web-server)
- [OpenID Connect with Google](https://developers.google.com/identity/openid-connect/openid-connect)
- [Google OAuth consent configuration](https://developers.google.com/workspace/guides/configure-oauth-consent)
- [Gmail API authorization scopes](https://developers.google.com/workspace/gmail/api/auth/scopes)
- [Sheets API authorization scopes](https://developers.google.com/workspace/sheets/api/scopes)
- [Google OAuth verification and restricted-scope requirements](https://developers.google.com/identity/protocols/oauth2/production-readiness/restricted-scope-verification)
- [Cloud Run pricing](https://cloud.google.com/run/pricing)
