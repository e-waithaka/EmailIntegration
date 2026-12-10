# Outlook ⇄ Dynamics 365 CRM Connector (no licence cost)

A read-mode Outlook add-in (works in Outlook on the web, new Outlook, classic Windows, Mac) that talks
**directly to the Dataverse Web API as the signed-in user**. No server, no database, no client secret, no premium connectors.

| Feature | What happens in Dataverse |
|---|---|
| Participant lookup | Matches From/To/Cc against Contact, Account, User |
| Track email | Creates a completed Email activity (Received/Sent), parties resolved, Regarding set, de-duplicated on Message-ID |
| Attachments (optional) | Uploaded as `activitymimeattachment` (size-capped) |
| + Contact | One click for unknown senders |
| **Track whole conversation** | Tracks this email, marks the thread as *followed*, auto-tracks later messages you open, optionally backfills earlier ones (Graph) |
| Follow-up task | Task regarding the chosen record |
| Award | Creates a `vr_award` linked to the account/opportunity/contact |
| Compose | Track an email before it is sent |
| Regarding picker | Search Contacts, Accounts, Opportunities, Awards and every vr_/crf76_ activity table |

Read **docs/IMPLEMENTATION.md** for the full design, setup and rollout.

    npm install
    # edit src/config.js  (orgUrl, clientId, tenantId)
    BASE_URL=https://<host> PROVIDER="Your Org" npm run build    # -> dist/ (+ dist/manifest.xml)
    node --test tests/dataverse.test.js
