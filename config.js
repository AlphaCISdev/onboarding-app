// Alpha CIS Onboarding - site configuration.
// This file is PUBLIC (GitHub Pages). It holds IDs only, never secrets.
// Tenant ID, client ID, site hostname/path are not secrets; NEVER put a client secret here.
// See docs/SETUP.md for where each value comes from.
window.ONB_CONFIG = {
  // Entra ID > Overview > "Directory (tenant) ID"
  tenantId: "ebb02925-de40-4d76-827d-8c55d81bd56a",
  // Entra ID > App registrations > (SPA app) > "Application (client) ID"
  clientId: "1967cbb2-dc2e-4155-a12c-226a5e4ae52b",
  // Must exactly match the SPA redirect URI registered in Entra.
  redirectUri: "https://alphacisdev.github.io/onboarding-app/",
  // SharePoint site that holds the lists, e.g. hostname "contoso.sharepoint.com", sitePath "/sites/Onboarding"
  siteHostname: "alphacis.sharepoint.com",
  sitePath: "/",
  lists: {
    instances: "OnboardingInstances",
    steps: "OnboardingSteps",
    events: "OnboardingEvents"
  },
  // Delegated Graph scopes used for normal work. Sites.Manage.All is requested only when an admin clicks "Create lists".
  scopes: ["User.Read", "Sites.ReadWrite.All"],
  adminScopes: ["Sites.Manage.All"],
  // Access: only these email domains, plus guests invited to the tenant, may use the app.
  policyDomains: ["alphacis.com"],
  // Test mode (?mock=1) is off on the live site. It stays available on localhost. Never enable this to show real client data.
  allowMock: false,
  // Shared-state refresh interval (seconds), 30-60 recommended.
  refreshSeconds: 45
};
