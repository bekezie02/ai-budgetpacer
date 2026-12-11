# Engineering Decisions and Tradeoffs

## What it means

Making an engineering decision means selecting an approach to meet a requirement. Defending that decision means being able to explain:

1. **The requirement or constraint** — what problem are you solving?
2. **The options considered** — what reasonable alternatives were available?
3. **The choice and rationale** — why does this approach fit the current needs?
4. **The tradeoffs and risks** — what becomes harder, limited, or more expensive?
5. **When you would revisit it** — what change in scale, requirements, or evidence would justify another choice?

“Defend” does not mean claiming a choice is perfect. It means showing that the decision was deliberate, evidence-based, and open to revision.

## Example decisions for this project

### WeWeb frontend with a Node.js API on Cloud Run

- **Requirement:** Build a customer-facing interface without writing a React frontend from scratch, while keeping backend logic in JavaScript and deployable as a service.
- **Options:** WeWeb with Cloud Run; a fully custom React frontend; an all-in-one platform such as Bubble.
- **Rationale:** WeWeb provides a visual frontend builder while a separate Node.js API can own Google OAuth, business logic, and API secrets.
- **Tradeoffs:** The design depends on WeWeb's current hosting/export capabilities and plan limits. The separate frontend and API require careful CORS, session, and deployment configuration.
- **Revisit if:** Frontend portability, complex custom interactions, or platform cost becomes a major constraint.

### Server-side Google OAuth and token handling

- **Requirement:** Let each user sign in and authorize access to their own Sheets or Gmail without exposing credentials to the browser.
- **Options:** Handle delegated Google OAuth on a trusted backend; use a managed identity service where its integrations meet the requirements; keep data access limited to sign-in only.
- **Rationale:** A Cloud Run backend can protect the OAuth client secret and refresh tokens, verify users, and enforce per-user authorization before calling Google APIs.
- **Tradeoffs:** This requires implementing OAuth callbacks, session management, token protection, account disconnection, and handling Google's verification requirements for scopes.
- **Revisit if:** A managed provider offers the required delegated Google API access with a simpler, secure implementation.

### Firestore or Cloud SQL for application data

- **Requirement:** Persist app-specific user settings, connection metadata, and protected OAuth tokens.
- **Options:** Firestore; Cloud SQL; another managed database.
- **Rationale:** Choose only after defining query patterns, relationships, consistency needs, operational preference, and cost expectations. Firestore may fit document-oriented user settings; Cloud SQL may fit relational data and transactions.
- **Tradeoffs:** Firestore's document model differs from relational joins and constraints. Cloud SQL requires relational schema management and attention to connection pooling and instance costs.
- **Revisit if:** Actual data relationships, query needs, or operating costs no longer fit the selected database.

### Push notifications instead of SMS

- **Requirement:** Alert users on their phones without incurring a per-message SMS charge.
- **Options:** Web push / Firebase Cloud Messaging (FCM); SMS provider; email only.
- **Rationale:** Push can deliver an opt-in app/browser notification without the usual per-text provider charge; the notification can direct the user to Gmail for the full summary.
- **Tradeoffs:** Users must grant notification permission and register a supported device/browser. Push is not SMS and delivery/visibility depends on device settings. SMS has broader familiarity but generally incurs provider charges and requires a phone number and consent.
- **Revisit if:** Users need reliable phone-number-based delivery or testing shows push adoption is too low.

## Reusable decision record

For significant implementation choices, record a short decision using this format:

```text
Decision:
Date/status:
Context and constraints:
Options considered:
Chosen approach:
Why it fits:
Tradeoffs and risks:
Revisit when:
```

Keep decisions tied to requirements and evidence. If an assumption is unverified—such as a provider's current free-tier limit—label it as an assumption and verify it before relying on it in production.
