// Alpha CIS Onboarding - site configuration.
// This file is PUBLIC (GitHub Pages). It holds IDs only, never secrets.
// Tenant ID, client ID, site hostname/path are not secrets; NEVER put a client secret here.
// See docs/SETUP.md for where each value comes from.
window.ONB_CONFIG = {
  // Entra ID > Overview > "Directory (tenant) ID"
  tenantId: "YOUR_TENANT_ID",
  // Entra ID > App registrations > (SPA app) > "Application (client) ID"
  clientId: "YOUR_SPA_CLIENT_ID",
  // Must exactly match the SPA redirect URI registered in Entra.
  redirectUri: "https://alphacisdev.github.io/onboarding-app/",
  // SharePoint site that holds the lists, e.g. hostname "contoso.sharepoint.com", sitePath "/sites/Onboarding"
  siteHostname: "YOUR_TENANT.sharepoint.com",
  sitePath: "/sites/YOUR_SITE",
  lists: {
    instances: "OnboardingInstances",
    steps: "OnboardingSteps",
    events: "OnboardingEvents"
  },
  // Delegated Graph scopes used for normal work. Sites.Manage.All is requested only when an admin clicks "Create lists".
  scopes: ["User.Read", "Sites.ReadWrite.All"],
  adminScopes: ["Sites.Manage.All"],
  // Shared-state refresh interval (seconds), 30-60 recommended.
  refreshSeconds: 45
};
