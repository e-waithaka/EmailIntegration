// ---------------------------------------------------------------------------
// These three values are normally injected at build time from GitHub repository variables
// (CRM_ORG_URL, CRM_CLIENT_ID, CRM_TENANT_ID), so the committed file can stay as placeholders.
// For a local build you can edit them here instead.
// EDIT THESE THREE VALUES. None of them are secrets (this is a public SPA client,
// there is NO client secret anywhere in this project).
// ---------------------------------------------------------------------------
window.CRM_CONFIG = {
  // Your Dataverse / Dynamics 365 environment URL, no trailing slash
  orgUrl: "https://villagereachcrmsandbox.crm.dynamics.com",
  // Application (client) ID of the Entra ID app registration (see docs/IMPLEMENTATION.md, step 1)
  clientId: "59e32ec6-9583-46b0-be92-49aae95f2ab0",
  // Directory (tenant) ID, or "organizations" to allow any work/school tenant
  tenantId: "30edb9ef-429f-4668-a4f5-eeea8fb2c36b",
  // Account to sign in with: '' = always let me choose (default), 'mailbox' = use the Outlook mailbox address,
  // or an explicit account such as 'you@villagereach.org'. Use this when your CRM account differs from your mailbox.
  loginHint: "",
  apiVersion: "v9.2",
  // Largest single attachment (bytes) the add-in will upload when "include attachments" is ticked
  // --- Conversation following (all optional) ---
  // Auto-track later messages of a followed conversation when you open them in Outlook
  autoTrackFollowed: true,
  // Include file attachments when a followed message is tracked automatically (each file is capped by maxAttachmentBytes)
  autoTrackAttachments: true,
  // Also track EARLIER messages when you click "Track whole conversation". Needs Microsoft Graph Mail.Read
  // (add it to the app registration, see docs/IMPLEMENTATION.md section 12). Off by default.
  enableBackfill: false,
  // Tenant used to sign in to the MAILBOX for backfill: "organizations" works for most; use the mailbox
  // tenant's ID when your mailbox lives in a different tenant than Dynamics.
  graphTenantId: "organizations",
  maxBackfill: 100,
  // Where the "following" marker is stored on the tracked Email. Default: the standard Sub-Category column.
  // follow: { field: "vr_followconversation", value: true },   // optional custom Two Options column
  // --- Search ---
  // Tables searched by the Find box. Activity-enabled tables whose logical name starts with one of searchPrefixes
  // are added automatically (so every vr_ / crf76_ table that can hold e-mails is searchable).
  searchTables: ["contact", "account", "opportunity", "vr_award"],
  searchPrefixes: ["vr_", "crf76_"],
  // Extra columns to match per table, e.g. { vr_award: ["vr_awardnumber"], contact: ["mobilephone"] }
  searchFields: {},
  // --- Award (replaces Case) ---
  awardTable: "vr_award",
  // Values for required columns when an award is created, e.g. { vr_status: 1 }
  awardExtraFields: {},
  // Column that receives the e-mail text (leave "" to skip)
  awardDescriptionField: "",
  // Single sign-on through Outlook (Nested App Auth). Falls back to the sign-in window automatically.
  nestedAppAuth: true,
  maxAttachmentBytes: 5 * 1024 * 1024,
  // Default follow-up task due date offset (days)
  defaultTaskDays: 3
};
