# Implementation guide: Outlook ⇄ Dynamics 365 at zero extra cost

## 1. The request, broken down

"Custom or no-financial-cost interaction of Outlook with CRM" really contains four separable needs:

1. **See CRM context while reading mail** (who is this sender, what are they linked to).
2. **Capture mail into CRM** (track the email, attachments, link to the right record).
3. **Act from the mail** (create contact, task, award) without switching apps.
4. **Automate in the background** (no clicks: mailbox → CRM, CRM → Outlook reminders).

## 2. Options and cost

| Layer | Approach | Extra cost | Covers | Trade-off |
|---|---|---|---|---|
| A | **Dynamics 365 App for Outlook** (out of box) | None beyond your D365 licences | 1, 2 (+ appointments) | Needs **server-side sync** enabled per mailbox; sync runs ~every 15 min; limited customisation |
| B | **This custom add-in** (Office.js + Dataverse Web API) | None: free Entra registration, free static hosting, API access is included in your D365 user licence | 1, 2, 3 | You own and maintain the code |
| C | **Power Automate flows** | Included with D365 use rights for flows in the context of the app (confirm against your licence) | 4 | Runs as a connection owner, not interactively |

**Recommendation:** start with **A** if your mailboxes can use server-side sync and the standard behaviour is enough; add **B** where users need
task/case creation, a custom regarding picker, or control over what is captured; add **C** for automation. B and A can coexist (both are add-ins),
but tell users which button to use to avoid double-tracking. B de-duplicates on Message-ID, A on its own tracking token, so they will not recognise each other's items.

## 3. Architecture (Layer B)

```
Outlook (any client)
  └─ task pane  https://<free static host>/taskpane.html     (HTML/JS only)
       ├─ Office.js: reads subject, body, participants, attachments
       ├─ auth.js ──► Office dialog ──► auth-dialog.js (MSAL.js, auth-code + PKCE)
       │                                   └─► Microsoft Entra ID ──► token for https://<org>.crm.dynamics.com/user_impersonation
       └─ dataverse.js ──► https://<org>.crm.dynamics.com/api/data/v9.2  (Bearer token = the user)
```

Key design decisions:

* **Delegated, not app-only.** Calls run as the user, so Dataverse security roles, business units and field security apply exactly as in the CRM UI. No service account, **no secret to leak or rotate**.
* **Auth in a dialog.** Outlook task panes can't host MSAL popups/redirects, so MSAL runs in an Office dialog (same origin), tries cached account → `ssoSilent` with the mailbox address → interactive. The token is handed back with `messageParent`, kept **in memory only** in the task pane, and refreshed 2 min before expiry or on a 401.
* **Idempotent tracking.** The internet Message-ID is stored in `email.messageid` and checked before create.
* **Email closed out correctly.** Created with parties and regarding, then PATCHed to *Completed / Received (4)* or *Sent (3)*, so it isn't an editable draft.
* **Back-dated.** `overriddencreatedon` preserves the original message time.
* **XML manifest** (not the unified JSON manifest): the XML add-in-only manifest is supported in production on **every** Outlook client including Mac and mobile, while the unified manifest does not yet cover Outlook on Mac or mobile (Microsoft docs, checked Dec 2026). Conversion later is a one-line command: `npx office-addin-manifest-converter convert manifest.xml`.
* **Least privilege.** Manifest permission is `ReadItem` only; Dataverse permissions come from the user's own security role.

## 4. Setup (about 45 minutes)

### Step 1: Entra ID app registration (free)
1. entra.microsoft.com → *App registrations* → **New registration**. Name `Outlook CRM Connector`; supported accounts: *this organisation only* (set `tenantId` in config to the directory ID) .
2. **Authentication** → *Add a platform* → **Single-page application** → Redirect URI: `https://<your-host>/auth-dialog.html` (add `https://localhost:3000/auth-dialog.html` for dev). No implicit-flow boxes.
3. **API permissions** → Add → *Dynamics CRM* → Delegated → **user_impersonation**. If your tenant blocks user consent, click *Grant admin consent*.
4. Copy **Application (client) ID** and **Directory (tenant) ID** into `src/config.js` together with `orgUrl` (e.g. `https://contoso.crm.dynamics.com`, from Power Platform admin centre → Environments).

### Step 2: Dataverse security
Users need, in their existing role: **Create/Read** on Email, Task, Contact, Award (vr_award), Activity MIME Attachment, **Read** on Account, Opportunity, User; **Append / Append To** on the records they link to. Standard *Salesperson* / *Customer Service Rep* roles already cover this. Test with a non-admin account first.

### Step 3: Host (free)
Any static HTTPS host works. Pick one:
* **GitHub Pages** (public repo, free): push this folder, enable *Pages → GitHub Actions*; the included workflow builds and deploys. *Private repos need a paid plan.* None of the config values are secrets, but a public repo does reveal your org URL, so keep it generic if that matters.
* **Azure Static Web Apps (Free plan)**, **Cloudflare Pages**, **Netlify**, or an internal IIS/nginx with a valid certificate.

Build manually if not using the workflow:
```
npm install
BASE_URL=https://<host>/<path> PROVIDER="Your Org" npm run build
# upload everything in dist/
```
`dist/manifest.xml` is generated with a stable add-in GUID (`addin-id.txt`, commit it) so redeploys update in place.

### Step 4: Install
* **Try it yourself (2 min):** Outlook on the web → open any email → *… → Get Add-ins → My add-ins → Custom add-ins → Add from URL* → `https://<host>/manifest.xml`.
* **Roll out to users:** Microsoft 365 admin centre → *Settings → Integrated apps → Upload custom apps → Office Add-in → Provide link to manifest file*, choose users/groups. Deployment can take up to 24 h to appear.

### Step 5: First run
Open an email → **CRM Connector** on the ribbon → *Sign in* (one click is required so the pop-up isn't blocked) → matched people appear.

## 5. Testing checklist
- [ ] Sign in as a non-admin; confirm `WhoAmI` succeeds.
- [ ] Email from a known contact → shows *Contact* tag; Regarding pre-filled.
- [ ] **Track** → Email activity in CRM, Completed/Received, From/To parties linked, correct regarding. Track again → banner "Already tracked".
- [ ] Sent-items message → direction Outgoing, status Sent.
- [ ] Attachment ≤ cap uploaded; larger skipped with a message.
- [ ] Unknown sender → *+ Contact* creates it and links it.
- [ ] Task and Award appear with correct regarding/customer.
- [ ] Repeat in **Outlook on the web, new Outlook, classic Windows, Mac**.

## 6. Verify-against-your-org items (honest caveats)
This build was unit-tested (Dataverse client against a mocked API) and UI-tested in a headless browser with Outlook/Dataverse mocked. It has **not** been run against a live tenant, and the manifest could not be sent through Microsoft's online validator from the build sandbox. Before go-live check:

1. **Navigation property names** used for *regarding* binds (`regardingobjectid_<entity>_email`, `_task`) and `customerid_<entity>`. Confirm in `https://<org>/api/data/v9.2/$metadata` if a create returns "undeclared property". Standard names are built in one place; for custom tables such as `vr_award` they are read from Dataverse metadata at run time.
2. **Custom required fields** on Contact/Case in your org will make quick-create fail with a clear message: add them to the payloads.
3. Run `npx office-addin-manifest validate dist/manifest.xml` on a machine with internet access.
4. If Outlook on Mac blocks the sign-in dialog, ensure `https://login.microsoftonline.com` is in `AppDomains` (already included) and pop-ups aren't blocked.

## 7. Security & privacy notes
* No secrets in the repo; PKCE auth-code flow; token held only in memory (MSAL's cache in the dialog uses `localStorage` of your host's origin: host on a dedicated origin you control).
* The add-in uploads email content to **your own** Dataverse only; there is no third-party backend.
* Set a Content-Security-Policy header on the host if it supports it: allow `self`, `appsforoffice.microsoft.com`, `login.microsoftonline.com`, `*.dynamics.com`.
* Users can only create/see what their Dynamics security role allows.

## 8. Layer A: zero-code option (Dynamics 365 App for Outlook)
1. Settings → Email Configuration → set **Process Email Using = Server-Side Synchronization** (default sync method).
2. Make sure each user's mailbox record is *Approved* and *Test & Enable*d with incoming/outgoing email and appointments/contacts/tasks = Server-Side Sync.
3. Settings → *Dynamics 365 App for Outlook*: tick *automatically add to all eligible users* (or per user). Users need the **App for Outlook** privileges in their role.
4. Known behaviour: tracked items show *Pending* until sync completes (about 15 minutes).

## 9. Layer C: automation recipes (Power Automate)
**Recipe 1: Shared mailbox → Case.** Trigger *When a new email arrives in a shared mailbox (V2)* (Office 365 Outlook, standard). Steps: *List rows* Contacts where `emailaddress1 eq '@{triggerOutputs()?['body/from']}'` → *Add a new row* Case (title = subject, customer = contact) → *Add a new row* Email (regarding = case). 
**Recipe 2: CRM task → Outlook reminder.** Trigger *When a row is added, modified or deleted* (Tasks, Added, scope *Organisation*, filter `scheduledend ne null`). *Delay until* due − 1 day → *Create event (V4)* in the owner's calendar (subject, link to the record).
Check that both connectors show no premium badge in your environment; Dataverse and Office 365 Outlook are standard connectors.

## 10. Extending
* Compose-mode "Track on send" (`MessageComposeCommandSurface` + `OnMessageSend` event): add a second `Form` and an event runtime.
* Calendar appointments (`ItemRead` for appointments → create Appointment activity).
* Per-org field mappings: add a `mapping` block to `src/config.js` and read it in `dataverse.js`.
* Telemetry: none by default; add Application Insights (free tier) if you want usage data.

## 11. Maintenance
Rebuild/redeploy to update (users get the new code immediately, since the manifest only points at the host). Bump `<Version>` in the template only when the manifest itself changes (new buttons, permissions). Add-in GUID lives in `addin-id.txt`; never change it.

## 12. Track whole conversation (follow a thread)

**What the button does.** *Track whole conversation* tracks the open email as an Email activity, marks it as **followed**, and from then on every later message in the same thread is tracked automatically **when you open it with the add-in** (pin the pane with the pin icon so it follows the message you select). Optionally it also tracks the *earlier* messages (backfill). *Stop following this conversation* clears the marker; already-tracked emails stay in CRM.

**How a thread is recognised.** From the message headers (`Message-ID`, `In-Reply-To`, `References`), the same identity every mail client uses. A reply is "followed" when any message in its `References` chain is a tracked Email carrying the follow marker. The marker is stored on the Email activity in the standard **Sub-Category** field (value `Follow conversation`), so **no new tables or columns are needed**. To use your own Two Options column instead, create it on Email and set `follow: { field: "vr_followconversation", value: true }` in `config.js`. Use that if Dynamics in your org refuses edits to completed emails (see below).

**Replies pick up the same Regarding record** as the followed message.

### What it cannot do on its own (platform limits)
| Wish | Limit | What to do |
|---|---|---|
| Track replies you never open | Outlook add-ins have no "new mail arrived" event | Pin the pane and open the message, or add the Power Automate flow below |
| Track replies you send | Your sent reply is only tracked when you open it from Sent Items with the pane | Same as above |
| Earlier messages | Add-ins can no longer list a conversation (EWS is retired). Needs Microsoft Graph | Turn on backfill (below) |
| Messages where a mail client dropped `References` | Thread link is lost | Track that message once with the button; later replies follow again |
| Converting a plain-tracked email to followed | Updates a *completed* email. Some orgs block this | Use the custom Two Options column |

### Turn on backfill of earlier messages (optional)
1. Entra → app registration → **API permissions → Add a permission → Microsoft Graph → Delegated → `Mail.Read`**.
2. Backfill signs in to the **mailbox**. If your mailbox tenant differs from the Dynamics tenant (guest setups), the app must be **multitenant** and `Mail.Read` consented in the mailbox tenant (users can usually consent themselves; otherwise an admin uses `https://login.microsoftonline.com/<mailbox-tenant-id>/adminconsent?client_id=<clientId>`).
3. In `config.js`: `enableBackfill: true`, and `graphTenantId: "organizations"` (or the mailbox tenant GUID). 
4. First use shows one extra sign-in window for the mailbox. Backfill tracks up to `maxBackfill` (default 100) earlier non-draft messages, without attachments.

### Fully automatic future tracking (Power Automate, not included)
To track replies without opening them, build one flow per mailbox owner: trigger **When a new email arrives (V3)** → look up Email activities whose `messageid` is in the new message's `In-Reply-To` / `References` headers **and** whose `subcategory` equals `Follow conversation` → if found, create the Email activity (same Regarding) and set the same marker. Check that the trigger in your environment exposes the internet headers (otherwise use `conversationId` matching with a custom column). This part has not been built or tested here.

### Config options (all optional)
`autoTrackFollowed` (default true) · `enableBackfill` (default false) · `graphTenantId` · `maxBackfill` · `follow: { field, value }`.

## 13. Attachments, several Regarding records, automatic sign-in

**Attachments.** They are uploaded to the Email *before* it is closed as Received/Sent (Dynamics does not accept attachments on a completed email). Each file is capped by `maxAttachmentBytes` (default 5 MB). If a file is skipped or rejected, the confirmation message now says which file and why. Followed messages tracked automatically include their attachments (`autoTrackAttachments`, default true; set false to switch off).

**Several Regarding records.** A Dynamics email has exactly one *Regarding* record. To track one email under several records the add-in creates the email once for the primary record (marked ★) and a **linked copy** for each extra record, so the email appears on every record's timeline. Add records with **+ Regarding** next to a matched person or with the search box (Add). Contacts who are on the email are already linked as participants, so they see it on their timeline even without a copy. Followed threads reuse the same set of records for later messages. The cost is duplicate email records and, when attachments are included, one copy of each file per record.

**Automatic sign-in.** After the first successful sign-in the pane signs in by itself next time it opens (a short Microsoft window may flash and close). The *Sign in* button stays as a fallback and *Use a different account* still works. Version 2 adds Nested App Authentication (section 14), which removes the window entirely.

**Why followed replies still need the pane open.** Outlook add-ins cannot run when mail arrives. A reply is tracked when you select it with the pane open, so **pin the pane** (pin icon) and select replies one after another. Replies you never open need a server-side flow (see section 12).

**Message IDs.** Some Outlook clients return the Message-ID without angle brackets. IDs are now stored in `<bracketed>` form and looked up in both forms, so replies are matched to a followed thread either way.


## 14. Version 2: all-record search, Awards, compose mode, single sign-on

**Search finds everything.** The Find box searches several tables at once: Contact, Account, Opportunity, `vr_award` plus every activity-enabled table whose name starts with `vr_` or `crf76_` (found through Dataverse metadata, cached 7 days). Every word you type must match in one of a table's name columns, so "jane donor" works. Results are grouped by table; **Include inactive** shows deactivated records (badged *inactive*; the old version hid them, which is why records seemed to be missing); **Search every table** covers all activity-enabled tables. Recent picks and suggested records (open opportunities and awards of the people on the email) appear as one-click chips. Tune it in `config.js`: `searchTables`, `searchPrefixes`, `searchFields` (extra columns per table).
Only tables with *Activities* enabled can be a Regarding record; other results show "n/a". Donor data that lives in Contact/Account is covered by default.

**Award replaces Case.** The Case section is gone. *Create award from email* inserts a row in `awardTable` (default `vr_award`): primary name = email subject (cut to the column length), linked to the selected/matched Account, Opportunity or Contact **only when the table has exactly one lookup to that table**. The new award is added to Regarding so the email can be tracked against it. If your award table has required columns, set `awardExtraFields` (e.g. `{ "vr_status": 1 }`); `awardDescriptionField` receives the email text.

**Track before sending (compose mode).** The CRM button now also appears when you write a message. *Track this email now* saves the message in CRM as an open **draft** email (recipients, Regarding, attachments) and remembers the CRM ids on the message. *Update the CRM copy* re-saves after you edit (it replaces the draft); *Remove from CRM* deletes it. When you later open the message from **Sent Items** with the pane, the add-in finds the draft, stores the final subject/text/Message-ID and closes it as **Sent**, so replies link to it. Ticking *Track the whole conversation* marks it followed; writing a reply (Re:) to a followed thread pre-fills Regarding and ticks it. Limit: Outlook add-ins cannot run at the moment of sending without an admin-only event add-in, so a draft that is never opened from Sent Items stays an open draft in CRM.
Compose mode needs the **new manifest** (section 15).

**Single sign-on.** The pane first tries Nested App Authentication (the token is brokered by Outlook itself: no sign-in window, no click). If that is unavailable (older Outlook, missing redirect URI) it falls back to the sign-in window, remembered in browser storage and Outlook roaming settings, and connects automatically on open. After *Use a different account* the window is preferred on this computer.
To enable NAA add one more **Single-page application** redirect URI to the app registration: `brk-multihub://e-waithaka.github.io` (host only, no path). Turn off with `nestedAppAuth: false`.

## 15. Deploying version 2, and moving to production

1. Extract the update zip over the project, commit, push; wait for the Pages workflow.
2. **Re-add the add-in** (manifest changed: compose button): Outlook → Get Add-ins → My add-ins → Custom add-ins → remove the old one → Add from file → the new `manifest.xml` (from `https://<site>/manifest.xml`). Restart Outlook.
3. **Production switch:** change the GitHub repository variable `CRM_ORG_URL` to the production environment URL (Power Platform admin center → Environments → *Environment URL*), then **Actions → Deploy → Run workflow** (changing a variable does not trigger a build). Check `https://<site>/config.js` shows the new URL. Same tenant and the same app registration work unchanged; production users need a licence and a security role with the privileges in section 5. Run the checklist in section 7 against production with a pilot user.
4. For a company-wide rollout use Microsoft 365 admin center → Settings → Integrated apps → Upload custom apps (Office Add-in, manifest URL) and assign the pilot group, then everyone. Admin consent link: `https://login.microsoftonline.com/<tenant>/adminconsent?client_id=<clientId>`.
5. Keep a second copy (another repo/site and add-in ID) pointed at the sandbox if you still need to test changes before they reach users.

**Tracking replies you never open.** Not possible inside an add-in. For truly automatic tracking when someone says "track conversation", add the Power Automate flow described in section 12 (trigger *When a new email arrives (V3)*, match `In-Reply-To`/`References` to emails whose Sub-Category is `Follow conversation`). It is specified, not built.
