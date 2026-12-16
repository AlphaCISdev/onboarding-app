# Setup: Alpha CIS Onboarding app (GitHub Pages + Microsoft 365 + SharePoint)

Live URL: **https://alphacisdev.github.io/onboarding-app/**

You do this once, about 30 minutes. You need:
- A Microsoft 365 **Global Administrator** (or Privileged Role Administrator / Cloud Application Administrator plus someone who can grant admin consent).
- A **SharePoint site owner** for the site that will hold the data.
- Write access to the GitHub repo `AlphaCISdev/onboarding-app`, to edit `config.js`.

Nothing in this repo is secret. The tenant ID, client ID and site name in `config.js` are identifiers, not passwords.
**Never commit the bot's client secret.** It only goes into the bot's environment variables.

---

## 1. Choose the SharePoint site

All progress lives in three lists on one site. A dedicated site is safest, because people who can open the site can read and edit the onboarding data.

1. Go to **https://\<tenant\>.sharepoint.com** (or Microsoft 365 home > SharePoint).
2. Click **+ Create site** > **Team site** (or **Communication site**).
3. Name it, e.g. **Onboarding**. The address becomes `/sites/Onboarding`. Privacy: **Private**.
4. Add the Alpha CIS staff who should use the app as **Members**. Members can edit lists, which is what the app needs.
5. Note the two values you'll need later:
   - **siteHostname**: e.g. `alphacis.sharepoint.com` (the part after `https://`)
   - **sitePath**: e.g. `/sites/Onboarding`

An existing site works too. Use its hostname and `/sites/<name>` path.

## 2. Register the web app (SPA) in Entra

1. Go to **https://entra.microsoft.com** and sign in as an admin.
2. Left menu: **Identity** > **Applications** > **App registrations** > **+ New registration**.
3. **Name:** `Alpha CIS Onboarding (web)`.
4. **Supported account types:** *Accounts in this organizational directory only (Single tenant)*.
5. **Redirect URI:** choose platform **Single-page application (SPA)** and enter exactly
   `https://alphacisdev.github.io/onboarding-app/` (with the trailing slash).
6. Click **Register**.
7. On the **Overview** page, copy:
   - **Application (client) ID**, which goes into `clientId`
   - **Directory (tenant) ID**, which goes into `tenantId`
8. Left menu: **Authentication**. Confirm the SPA redirect URI is listed. Leave both *implicit grant* boxes (Access tokens / ID tokens) **unchecked**. MSAL uses auth code + PKCE.
   - Optional for local testing: **Add URI** `http://localhost:8000/`. To use it, temporarily set `redirectUri` in `config.js` to that value on your machine. Don't commit that change.
9. Left menu: **API permissions** > **+ Add a permission** > **Microsoft Graph** > **Delegated permissions**. Add:
   - `User.Read` (usually already there)
   - `Sites.ReadWrite.All`, which reads and writes list items the *signed-in user* can already access
   - `Sites.Manage.All`, which is only used when an admin clicks **Create lists** (it creates lists and columns)
10. Click **Grant admin consent for \<your org\>** > **Yes**. The Status column should show green checks.
11. **Required hardening (do this in Entra, not in the app):**
    - **Enterprise applications** > *Alpha CIS Onboarding (web)* > **Properties** > set **Assignment required?** to **Yes**. Then under **Users and groups**, assign only the Onboarding (or staff) group, so nobody else in the tenant can sign in to this app.
    - **Protection** > **Conditional Access** > **+ Create new policy**. Name it e.g. `Require MFA for Onboarding app`. Assign it to the same users or group (or all users). Cloud apps: this enterprise app (or all cloud apps). Grant: **Require multifactor authentication**. Enable the policy. MFA cannot be reliably forced from the app itself; an existing Microsoft session can also skip a prompt until this policy (or Security Defaults) requires it.
    - Confirm **Security Defaults** are on *or* that the Conditional Access policy above is on. Don't turn Security Defaults off unless CA is already replacing them.

> Delegated permissions never exceed the signed-in user's own SharePoint rights. With `Sites.ReadWrite.All`, a person can only touch lists on sites they already have access to. A narrower option is delegated `Sites.Selected`, but it needs per-site grants and isn't covered here.

## 3. Fill in `config.js`, then commit

In GitHub, open `config.js` > pencil icon (**Edit**) and replace the placeholders:

```js
tenantId: "<Directory (tenant) ID from step 2.7>",
clientId: "<Application (client) ID from step 2.7>",
redirectUri: "https://alphacisdev.github.io/onboarding-app/",
siteHostname: "alphacis.sharepoint.com",   // from step 1.5
sitePath: "/sites/Onboarding",             // from step 1.5
```

Leave `lists`, `scopes` and `refreshSeconds` as they are unless you need different list names. Click **Commit changes**. GitHub Pages republishes in about 1 minute.

## 4. Turn on GitHub Pages (if not already)

1. Open the repo **AlphaCISdev/onboarding-app** > **Settings** > **Pages**.
2. **Source:** *Deploy from a branch*. **Branch:** `main`, folder **/ (root)**. Click **Save**.
3. After about 1 minute, the page shows *Your site is live at https://alphacisdev.github.io/onboarding-app/*.

## 5. Create the SharePoint lists (once)

1. Open https://alphacisdev.github.io/onboarding-app/ and click **Sign in with Microsoft**, signed in as a **site owner**.
2. You'll see *SharePoint lists not found*. Click **Admin** (top right) > **Create lists**. Accept the consent prompt if one appears.
3. The log shows `OnboardingInstances`, `OnboardingSteps` and `OnboardingEvents` being created. Then the app opens.
4. You can click **Create lists** again at any time. It only adds lists or columns that are missing and never deletes anything.

## 6. Bot access (app-only, for Grok Bot's `bot/botctl.py`)

Use a **separate** app registration with **Sites.Selected**, so the bot can only reach the onboarding site.

### 6a. Register the bot app
1. Entra > **App registrations** > **+ New registration**.
   Name `Alpha CIS Onboarding (bot)`, *Single tenant*, **no redirect URI**. Click **Register**.
2. Copy its **Application (client) ID**, which becomes `ONB_CLIENT_ID`. The tenant ID is the same as before (`ONB_TENANT_ID`).
3. **Certificates & secrets** > **Client secrets** > **+ New client secret**. Description `botctl`, expiry 6 or 12 months. Click **Add**.
   Copy the **Value** right away, because it's only shown once. That's `ONB_CLIENT_SECRET`. Put it straight into the bot's secret store, not in chat, email or the repo.
4. **API permissions** > **+ Add a permission** > **Microsoft Graph** > **Application permissions** > search **Sites.Selected** > check it > **Add permissions**.
5. Click **Grant admin consent for \<org\>** > **Yes**.

At this point the bot can't reach any site yet. Next, grant it the onboarding site only.

### 6b. Find the site ID
1. Open **https://developer.microsoft.com/graph/graph-explorer** and sign in as the admin.
2. Run **GET** `https://graph.microsoft.com/v1.0/sites/alphacis.sharepoint.com:/sites/Onboarding?$select=id,displayName`
   (use your hostname and path).
3. Copy `id`. It looks like `alphacis.sharepoint.com,1111…,2222…`. That's `ONB_SITE_ID`.

### 6c. Grant the bot write access to that one site
**Option A: Graph Explorer**
1. In Graph Explorer, click your profile > **Consent to permissions**, search **Sites.FullControl.All** and click **Consent**. This lets *you, the admin,* manage site permissions.
2. Method **POST**, URL `https://graph.microsoft.com/v1.0/sites/<ONB_SITE_ID>/permissions`, body:
   ```json
   {
     "roles": ["write"],
     "grantedToIdentities": [
       { "application": { "id": "<ONB_CLIENT_ID>", "displayName": "Alpha CIS Onboarding (bot)" } }
     ]
   }
   ```
3. Click **Run query**. The expected result is `201 Created`.
4. Check it with **GET** `https://graph.microsoft.com/v1.0/sites/<ONB_SITE_ID>/permissions`. The bot app should be listed with role `write`.
5. Optional: remove the Sites.FullControl.All consent from Graph Explorer afterwards (Entra > Enterprise applications > *Graph Explorer* > Permissions).

**Option B: PnP PowerShell** (if you already use it)
```powershell
Connect-PnPOnline -Url https://alphacis.sharepoint.com/sites/Onboarding -Interactive -ClientId <your PnP app id>
Grant-PnPAzureADAppSitePermission -AppId <ONB_CLIENT_ID> -DisplayName "Alpha CIS Onboarding (bot)" -Site https://alphacis.sharepoint.com/sites/Onboarding -Permissions Write
```

> `write` is enough for the bot: it reads and writes list items. Lists are created from the web app (step 5), not by the bot.
> Simpler but broader alternative: give the bot app `Sites.ReadWrite.All` (Application) instead of Sites.Selected. Not recommended, because it can then write to every site in the tenant.

### 6d. Run the bot CLI
```bash
pip install requests
export ONB_TENANT_ID=...        # from the bot's secret store, never in the repo
export ONB_CLIENT_ID=...
export ONB_CLIENT_SECRET=...
export ONB_SITE_ID=...
python3 bot/botctl.py health
python3 bot/botctl.py list-queue
python3 bot/botctl.py set-status <instance-id> nc-1.1 --queue running --status in_progress
python3 bot/botctl.py set-status <instance-id> nc-1.1 --queue completed --status needs_input --result "Draft 'Welcome to…' ready in Outlook Drafts"
```

### 6e. Keep Grokbot creating new customers (runs all the time)

When someone clicks **+ New client** in the app, the request waits in SharePoint until Grok Bot picks it up.
The form requires the main contact's name and email. A request that is missing either is marked `needs_input`
and nothing is created in Atera. This command checks every minute, creates the customer in Atera
(duplicate check first, then create, then a read-back check, then the Atera ID is written back so the app shows **Ready (Atera #id)**),
and then auto-queues the single next Grokbot step when every earlier catalog step is done, N/A or Partially complete (it only sets queue flags; it does not run the steps). It also recounts Atera/Cynet agents for onboardings someone currently has open in the guide (or after they click Refresh), and writes the machine list and status:

```bash
python3 bot/botctl.py watch-customer-requests            # every 60 seconds; Ctrl+C stops it
python3 bot/botctl.py watch-customer-requests --dry-run  # first time: shows what it would create, creates nothing
```

It needs the four `ONB_*` variables above plus the Atera API key that `bot/atera_write.py` already uses. It prints one line
per round that found work and keeps going after errors (a lost connection or an expired secret is logged and retried).

To keep it running after a restart on Linux, save this as `/etc/systemd/system/onb-customers.service`
(change the paths and the user), put the variables in `/etc/onb-bot.env` (readable by that user only), then run
`sudo systemctl enable --now onb-customers` and check it with `journalctl -u onb-customers -f`:

```ini
[Unit]
Description=Alpha CIS onboarding: create new customers in Atera
After=network-online.target

[Service]
User=grokbot
WorkingDirectory=/workspace/onboarding-app
EnvironmentFile=/etc/onb-bot.env
ExecStart=/usr/bin/python3 bot/botctl.py watch-customer-requests --every 60
Restart=always
RestartSec=30

[Install]
WantedBy=multi-user.target
```

If the app keeps showing **Atera customer: on its way** for more than 5 minutes, this service is not running.

## 7. Test mode

`?mock=1` runs the whole UI in memory, with no SharePoint and only fictional sample data. Nothing is saved, and a reload starts empty. It is **disabled on the live GitHub Pages site**. Use it on localhost (for example `http://localhost:8000/?mock=1`), or temporarily set `allowMock: true` in `config.js` (do not leave that enabled in production, and never point mock mode at real client data).

## 8. Recommended admin settings (Entra, SharePoint, GitHub)

The app cannot change these. They are what actually keep the tool from being used by "just anyone," and what produce an MFA prompt.

1. **Require MFA** with a Conditional Access policy (step 2.11) or Security Defaults. That is why a sign-in may not currently prompt for MFA: Entra is not asking for it, or the person already has an MFA claim on an existing session.
2. Set **Assignment required?** to **Yes** on the *Alpha CIS Onboarding (web)* enterprise app and assign only the Onboarding group (step 2.11).
3. Restrict SharePoint: the lists currently live on the **root** site (`https://alphacis.sharepoint.com`). Break inheritance on `OnboardingInstances`, `OnboardingSteps` and `OnboardingEvents` (or move them to a dedicated site) and grant access only to the Onboarding group. Anyone who can already open that site and sign in could otherwise read or edit client records, because the app uses the signed-in user's own SharePoint rights.
4. Make the **GitHub repository private**. The AlphaCISdev org is on the GitHub Team plan, which allows GitHub Pages from private repos. The published Pages site is still publicly reachable on Team (private Pages need Enterprise Cloud), so the Microsoft sign-in remains what protects client data. Making the repo private hides the source, catalogs and setup notes from the public.
5. Keep **Supported account types** on the app registration set to *Accounts in this organizational directory only (Single tenant)*.

## Troubleshooting
| Symptom | Fix |
|---|---|
| "Not configured yet" | `config.js` still has `YOUR_…` placeholders (step 3). |
| AADSTS50011 redirect URI mismatch | The SPA redirect URI in Entra must exactly equal `redirectUri` in config.js, including the trailing slash. |
| AADSTS65001 / consent required | Click **Grant admin consent** on the web app (step 2.10). |
| "Can't reach the SharePoint site" | Check `siteHostname` / `sitePath`, and that the user is a member of the site. |
| "Access denied" when creating lists | The user must be a site **owner**, and `Sites.Manage.All` must be consented. |
| "Someone else changed this…" | Two people edited the same step at once. The app reloads the latest version; redo the change. |
| Bot `403` | The Sites.Selected grant (6c) is missing or was made for the wrong app ID or site. |
