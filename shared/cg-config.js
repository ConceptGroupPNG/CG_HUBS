/* =====================================================================
   CG HUBS - central settings, used by every app in this repository.

   THIS REPOSITORY IS PUBLIC. Put IDs and addresses here only - never
   passwords, client secrets, staff data or customer data.
   (Client IDs and the tenant ID are not secrets: every browser that
   opens a Hub already receives them. Access is controlled by Microsoft
   sign-in and SharePoint permissions, not by hiding these values.)
   ===================================================================== */

const CG_TENANT = {
  TENANT_ID: "ea9e105c-2df6-47ef-a8e3-b4aa1d788423",
  SP_HOST:   "conceptcompg.sharepoint.com"
};

/* ---------------------------------------------------------------------
   The apps. One entry per folder in this repository.

   status:
     "on"      - shown on the launcher for everyone
     "off"     - hidden from the launcher; its address shows "not available"
     "preview" - shown only to the emails in CG_PREVIEW (for testing)
   device: "mobile" (optional) - the launcher marks the tile MOBILE, for
     apps that are mainly used on a phone
   group: "<Object ID>" (optional) - only members of this Microsoft 365
     security group can see and open the app. Leave it out to let every
     Concept Group account use the app. (Concept Time Mobile and CG Time
     Attendance use "CG Mobile Apps" while they are being trialled; remove
     their group to open them to all staff.)
   badge: "preview" (optional) - keep the PREVIEW badge on the launcher
     tile even after the app is switched "on" (e.g. while in trial).
   phone: "coming-soon" (optional) - on a phone, the app shows a
     "Mobile view coming soon" screen instead of the squeezed desktop
     layout (with a "Continue anyway" link). Remove it once the app has
     its own phone layout.
   Access to a Hub is controlled by `status` and `group` here, and by
   "Assignment required" on the app in Entra (Enterprise applications).
   SharePoint permissions still decide what data a person can read or
   change.

   Every app starts as "off" and is switched to "preview" when it has
   been brought into CG_HUBS, then "on" at switch-over.
   --------------------------------------------------------------------- */
const CG_APPS = [
  { key: "training",   folder: "training/",   name: "CG Training HUB",     unit: "Concept Training Services",
    site: "/sites/training.admin", clientId: "ebbfa226-c073-4421-a02a-606f8341e4ae", status: "on", group: "62168841-8dd9-49f6-b19d-d05f3c5933ab" /* CG HUBS – Training */, phone: "coming-soon" },

  { key: "psp",        folder: "psp/",        name: "PSP HUB",             unit: "Payroll Services PNG",
    site: "/sites/PSP_Test",       clientId: "29475230-5116-41fa-bca1-3c49c2e1dd95", status: "on", group: "2896ef88-bd01-4f15-8b61-1f5f40af44a6" /* CG HUBS – PSP */, phone: "coming-soon" },

  { key: "csa",        folder: "csa/",        name: "CSA HUB",             unit: "Brian Hart Consulting",
    site: "/sites/Concept_CSA",    clientId: "06c6cde1-c805-4bdf-94c8-b36213b557e9", status: "on", group: "274cdcba-c3f2-4d8d-aaee-815d42010a16" /* CG HUBS – CSA */, phone: "coming-soon" },

  { key: "sla",        folder: "sla/",        name: "SLA HUB",             unit: "Internal & Client Support",
    site: "/sites/Helpdesk",       clientId: "2489de0c-f15b-40d0-9468-a54a81bd4f34", status: "on", group: "692052ae-b624-44c9-9a19-8b76376a0c38" /* CG HUBS – SLA */ },

  { key: "time",       folder: "time/",       name: "CG Time",             unit: "Time, attendance & payroll",
    site: "/sites/CG_Time",        clientId: "b8139965-9ca3-493e-85b4-95f799f8e8ba", status: "on", group: "52a5230b-11d6-4e8a-b9c4-133410636660" /* CG HUBS – CG Time */,
    // "Appraise timesheets" on Payroll -> Hours - the AppraiseUrl of the
    // cg-time-appraisal stack in AWS (aws/cg-time-appraisal). Leave "" to
    // run only the checks, without Claude's written appraisal.
    appraisalApi: "https://lardj55v62.execute-api.ap-southeast-2.amazonaws.com/appraise" },

  { key: "mobile",     folder: "mobile/",     name: "Concept Time Mobile", unit: "Log consulting & support time",
    site: "/sites/CG_Time",        clientId: "ec5454e0-c794-419b-9ec9-464e9917ef3c", status: "on", group: "7da2e0cc-3717-43bf-a9d1-93c21fe8397a" /* CG Mobile Apps */, badge: "preview", device: "mobile" },

  { key: "attendance", folder: "attendance/", name: "CG Time Attendance",  unit: "Clock in / out",
    site: "/sites/CG_Time",        clientId: "04c72756-916b-4fed-aa36-a6771ea4e8dc", status: "on", group: "7da2e0cc-3717-43bf-a9d1-93c21fe8397a" /* CG Mobile Apps */, badge: "preview", device: "mobile",
    // Selfie check at clock in/out (experimental) - the address of the
    // cg-staff-face-api function in AWS. Leave "" to switch the check off.
    faceApi: "https://ggajahpgppa2kl2dfjfgj232gq0yuqur.lambda-url.ap-southeast-2.on.aws/" },

  // Platform monitoring for the administrator (and later an IT admin).
  // Read-only: its Entra app registration ("CG HUBS Mission Control") needs
  // only Sites.Read.All and User.Read. Until the registration exists the
  // page shows the set-up steps instead of signing in.
  { key: "control",    folder: "control/",    name: "Mission Control",     unit: "CG HUBS monitoring",
    site: "",                      clientId: "21ed36b8-f2ae-42ec-ab53-ef2c76cdfa01", status: "preview",
    scopes: ["Sites.Read.All", "User.Read"] }
];

/* ---------------------------------------------------------------------
   Telemetry - how the Hubs report usage and errors to Mission Control.

   Every Hub that writes to SharePoint adds one row per visit to
   `sessions` (refreshed every `heartbeatMinutes` while the Hub is open,
   with LastActive = when the person last clicked or typed in it) and one
   row per error to `errors`, on the CG_Platform site. People can only see
   their own rows; rows older than `keepDays` are removed automatically.
   The lists are created by setup/Setup-CGPlatformTelemetry.ps1.
   Set enabled: false to switch it off everywhere.
   --------------------------------------------------------------------- */
const CG_TELEMETRY = {
  enabled: true,
  site: "/sites/CG_Platform",
  sessions: "CG_HubSessions",
  errors: "CG_HubErrors",
  // One row per background service (e.g. the ZKTeco bridge), refreshed
  // every few minutes by the service itself - see CG_ALERTS.bridge
  heartbeats: "CG_Heartbeats",
  heartbeatMinutes: 2,
  keepDays: 90,
  maxErrorsPerSession: 20
};

/* ---------------------------------------------------------------------
   Alerts - Teams messages when something goes wrong, sent by a scheduled
   job in GitHub Actions (.github/workflows/alerts.yml, alerts/rules.js).

   clientId is the "CG HUBS Alerts" Entra app (read-only on the Hub
   sites). Its secret and the Teams address are GitHub secrets, never here.
   Each problem is announced once, reminded every `remindHours` while it
   lasts, and a "resolved" message follows when it clears.
   --------------------------------------------------------------------- */
const CG_ALERTS = {
  enabled: true,
  clientId: "8c3604ec-3837-4cfc-b622-6a20cf735f8a",
  remindHours: 6,
  // A Hub's lists can't be read, or people hit this many errors in an hour
  hubProblems: { enabled: true, errorsPerHour: 3 },
  // The ZKTeco bridge's heartbeat (its row in CG_Heartbeats): alert when the
  // bridge stops reporting, the device stops checking in with it, or its
  // SharePoint sync keeps failing. No alert until the bridge has reported
  // at least once (i.e. before the heartbeat version is installed).
  bridge: { enabled: true, key: "zkteco-bridge", downMinutes: 15, deviceMinutes: 15 }
};

/* ---------------------------------------------------------------------
   Mission Control - which SharePoint lists the Data Pulse watches.

   One entry per Hub: `app` is the Hub's key in CG_APPS above, `site` the
   SharePoint site the lists are on (leave it out to use the Hub's own
   site), and `lists` pairs the label shown on screen with the list's
   real name. Add or remove lists here - the page needs no change.
   A Hub with no lists still gets a tile, filled from telemetry.
   --------------------------------------------------------------------- */
const CG_MONITOR = {
  refreshMinutes: 3,          // how often the page re-reads the lists
  windowDays: 7,              // how far back the activity and user counts look
  hubs: [
    { app: "psp", lists: [
      ["Calendar", "PSP_Act_Calendar"], ["Billing", "PSP_Billing"], ["Clients", "PSP_Client_Details"],
      ["Quotes", "PSP_Quotes"], ["Invoices", "PSP_Invoices"] ] },
    { app: "sla", lists: [
      ["Tickets", "SLA_Tickets"], ["Agreements", "SLA_Agreements"], ["Work Orders", "SLA_WorkOrders"] ] },
    { app: "time", lists: [
      ["Time Entries", "CSA_TimeEntries"], ["Attendance Records", "CG_EmployeeTimeRecords"] ] },
    { app: "training", lists: [
      ["Attendees", "CG_Attendees"], ["Courses", "CG_Courses"], ["Course Runs", "CG_CourseRuns"],
      ["Quotes", "CG_Quotes"], ["Invoices", "CG_Invoices"], ["Payments", "CG_Payments"] ] },
    { app: "csa", lists: [
      ["Clients", "CSA_Clients"], ["CSA's", "CSA_List"], ["Documents", "CSA_Documents"] ] },
    // The phone apps write to CG Time's lists; their tiles show telemetry only.
    { app: "mobile", lists: [] },
    { app: "attendance", lists: [] }
  ]
};

/* ---------------------------------------------------------------------
   The launcher (the CG HUBS front page). It has its own small Entra app
   registration, "CG HUBS Launcher", with only User.Read - it needs to
   know who is signed in, not read any SharePoint data.
   --------------------------------------------------------------------- */
const CG_LAUNCHER = {
  clientId: "447f8eb4-833f-4a54-868b-19d0dd821124",
  scopes: ["User.Read"]
};

// Who people should ask for access (shown in "You don't have access" messages)
const CG_ACCESS_CONTACT = "Marcus Scully (mscully@concept.com.pg)";

// Sign-in emails that can see apps set to "preview"
const CG_PREVIEW = ["mscully@concept.com.pg"];
