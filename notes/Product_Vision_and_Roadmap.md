# Product Vision and Roadmap

## Product vision

AI BudgetPacer is intended to be a **connector and simplified control panel** for a user's existing financial tools—not a replacement for Google Sheets, Gmail, or the user's phone.

The user connects their Google account, configures the spreadsheet and notification preferences, and uses a visual frontend to initiate or manage finance workflows. The backend performs authorized work with the user's Google services. The spreadsheet remains the place where the user can inspect and manage their financial data; Gmail carries complete email summaries; phone notifications alert the user and direct them to the relevant service.

The planned implementation is a WeWeb frontend with a Node.js backend on Google Cloud Run. See the [WeWeb + Google Cloud Run architecture blueprint](./WeWeb_Google_Cloud_Run_Architecture_Blueprint.md) for infrastructure, OAuth, and migration details.

## Initial product scope

The first release should focus on helping users connect and coordinate the services they already use:

- **Google account:** Sign in and authorize only the Google API access needed for enabled features.
- **Google Sheets:** Let each user select or configure the spreadsheet used by their finance workflow. Read and update the user's authorized spreadsheet through the backend.
- **Gmail:** Send the user's finance summaries to their own Gmail account using explicitly granted Gmail authorization.
- **Phone notifications:** Send a short push notification when a summary is ready, with a tap action that opens Gmail or another relevant destination.
- **Frontend setup and controls:** Provide a simpler interface to configure connections, preferences, and supported finance actions without requiring users to operate Apps Script or edit code.

The app should explain what each connection enables, request permission in context where practical, show connection status, and provide a way to disconnect or revoke access.

## Notification experience

The full finance summary remains in email. A phone push notification is an alert, for example, “Your finance summary is ready.” The notification can have a tap action that opens Gmail; users can then read the full email there. The Gmail app or device may not reliably open a particular message across all platforms, so an inbox or other supported destination may be more dependable.

Firebase Cloud Messaging (FCM) is the planned push-delivery option to evaluate. Push notifications require user opt-in and device/browser registration; they are not SMS. Web push behavior and WeWeb support should be confirmed for the target browsers and devices before implementation. If the product later requires actual SMS, that is a separate feature with phone-number collection, consent, provider setup, and typically per-message charges.

## Later, optional features

Once the connector and core finance workflows are stable, users could opt into richer analysis based on their spreadsheet data:

1. **Charts and trends:** Monthly and yearly spending patterns, category comparisons, budget progress, and historical summaries.
2. **Forecasts:** Projections based on past data, with assumptions and uncertainty made visible.
3. **Goal planning:** Help users explore savings goals—such as a car or house purchase in two to five years—and estimate contributions or adjustments that may help reach them.

These should be optional capabilities layered on after the core integrations. They should not silently change budgets, move money, or make financial decisions for users. Clearly distinguish historical facts from estimates, explain assumptions, and let users review their data and goal inputs.

## Product principles

- **User-owned services and data:** Work with a user's own Google account and authorized files; avoid implying that signing into the app grants unrestricted access.
- **Least privilege:** Request only the API scopes necessary for features the user chooses.
- **Transparent actions:** Make clear whether a workflow reads Sheets, edits a spreadsheet, sends email, or sends a push notification.
- **User control:** Let users change notification preferences, disconnect Google, and request deletion of app-managed data and stored tokens.
- **Incremental delivery:** Deliver reliable setup, spreadsheet workflows, and summaries before adding analytics or projections.
- **No unsupported promises:** Confirm provider pricing, quotas, platform support, and OAuth verification requirements before launch.

## Suggested delivery phases

| Phase | Outcome |
|---|---|
| 1. Connect and configure | Users sign in, authorize required Google access, select/configure their spreadsheet, and set summary preferences. |
| 2. Core finance service | Node.js backend performs the supported finance workflows, updates the spreadsheet, and sends the summary email. |
| 3. Phone alerts | Add opt-in FCM push notifications that alert users when an email summary is ready and provide a useful tap destination. |
| 4. Insights | Add optional charts and historical monthly/yearly views based on user-authorized data. |
| 5. Goal planning | Add optional, clearly labeled projections for user-defined goals such as a car or home purchase. |

