# Alpha CIS Onboarding

> **v3 (this folder):** same app, same SharePoint lists, same Grokbot queue, new simpler screens modelled on the AlphaCIS Onboarding Tracker.
> To go live, copy every file in this folder over the `AlphaCISdev/onboarding-app` repository (only `index.html`, `styles.css`, `app.js` and this README changed) and commit to `main`.
>
> What changed for people: a client board with an 8-stage tracker; each client page has a **Next up** bar, a **Client & agreement** box,
> and one card per stage (Intake, Accounts, Billing, Agent rollout, Cynet security, Assessment, Migration, Reporting) holding the same 24 steps.
> Emails fill in the contact, provider, install link and your name. **Run Grokbot** queues a step exactly as before. Held steps have an **Approve** button.
>
> Where the new data goes: the client & agreement details are saved as a "Customer details" note on the onboarding (the `Notes` column of
> `OnboardingInstances`), which Grokbot already reads in `list-queue`. No new lists or columns. Steps for services not in the agreement are set to N/A
> automatically, with an `[auto]` note, and come back if the service is ticked again.

**Live:** https://alphacisdev.github.io/onboarding-app/ · **Test mode (no sign-in, in-memory):** https://alphacisdev.github.io/onboarding-app/?mock=1

A static web app (GitHub Pages, no build step) for running onboardings with shared, live progress.

- **Four tracks:** New Client (MSP, 24 steps in 6 phases; Team sends the client emails by hand, Grokbot does the system work), New Employee (10), Software Setup (8) and Custom (2 starter steps, plus your own).
- **Multiple onboardings at once**, each with a progress bar, section checklists, click-by-click guides, owner tags (Team / Grokbot / Client; stored as MANUAL, BOT, BOT+CLIENT, CLIENT), an approval policy (below), statuses (todo, in progress, needs input, partially complete, done, skipped), shared notes, approvals and an activity log.
- **Customers list + customer page** in the light GitHub-app style: big percent bar, phase cards, steps that wait on earlier steps. **Auto-run Grokbot steps** (per client, default on): when every earlier step in that track's catalog order is done, N/A or Partially complete, `botctl.py auto-queue` (also run each minute by the customer watcher) queues only the single next Grokbot step. A partial nc-4.2 (one verified agent in, not every expected endpoint yet) does not block later steps and is re-queued each cycle for a quiet recount. Later steps wait, including when a Team/manual step is up next. Manual and email steps are never queued. Steps already marked done out of order stay done. Held steps (purchases, report recipients, contact writes) become **needs input** until someone approves them. A per-step **Pause** stops auto-run for that step. You can still queue a failed or needs-input step by hand. Grok Bot picks queued steps up with `bot/botctl.py`, does the work and writes back the status and result.
- **New customer button** (Customers page): name (required), primary domain, main contact name and email (both required) and notes. No address, ZIP or phone. It only records a request in SharePoint (`AteraCustomerId = pending_atera` plus a structured note, and optionally the 24 steps, never queued). Within about a minute Grok Bot creates the Atera customer (`botctl.py watch-customer-requests`, running as a service on the bot's machine, see docs/SETUP.md 6e; each round is `process-customer-requests`: duplicate check by name/domain first, a duplicate changes nothing and shows **Duplicate (needs review)**; otherwise the id is verified and shown as **Ready (Atera #id)**). A request missing the main contact name or email is marked **Needs contact** (`needs_input`) and nothing is created in Atera. Grok Bot then adds the main contact typed into the form (name + e-mail) to the new customer as its contact person, so Atera's own e-mail reaches them; only that contact, only on that customer, and a contact problem is noted without undoing the customer. The browser never talks to Atera and holds no Atera key. If the checkbox "Start the 24-step onboarding now" is off, the customer page offers **Start onboarding** later.
- **Sign-in** with Microsoft 365 (MSAL, auth code + PKCE). **Shared state** lives in three SharePoint lists (`OnboardingInstances`, `OnboardingSteps`, `OnboardingEvents`) through Microsoft Graph. eTags prevent silent overwrites, and the app refreshes every 45 seconds. No app data is kept in the browser.
- Without configuration, the site shows a "Not configured yet" screen. `?mock=1` is always available for testing.

## Files
| File | Purpose |
|---|---|
| `index.html`, `styles.css`, `app.js` | The app |
| `config.js` | Tenant ID, client ID, SharePoint site and list names (placeholders until set up) |
| `catalog.json` | Track and step definitions (v2): guides, bot methods, done criteria, `depends`, `gate_label`, `merged_from`, email text for manual steps |
| `catalog-legacy.json` | The old 39-step New Client definitions, so onboardings created before the redesign keep working (the app and botctl look in `catalog.json` first) |
| `bot/botctl.py` | Bot CLI (app-only Graph): `health`, `auto-queue` (the single next Grokbot step -> queued, or needs_input if held; also re-queues a partial nc-4.2 for a recount), `list-queue`, `list-instances`, `show`, `set-status`, `note`, `create-instance`, `archive`, `process-customer-requests` (New customer requests -> Atera customers; `--dry-run` available), `watch-customer-requests` (process-customer-requests then auto-queue, every minute), `find-it-document` (read-only: pick up the returned IT Information Document from the customer's Atera tickets), `agent-rollout` (read-only: Atera/Cynet counts for nc-4.2), `catalog-info` (offline) |
| `bot/atera_write.py` | Guarded Atera API writes (customer/contact create/update, never delete). Dry run by default; `--execute` needs the step's requester to be covered by the approval policy (or the step's approval tick and `--approved-by`), or `--tool-request INSTANCE` (a signed-in New customer submission, customer-create only) or Allen's `--chat-approval` for a pre-instance create |
| `bot/cynet_api.py` | Guarded Cynet API helper for nc-3.1 (list-sites, find-site, create-site, get-site-token; never delete). Create is a dry run by default; `--execute` needs the exact Atera customer name, the step approval (or auto-policy) and no duplicate site. Needs the parent site GUID in `~/.config/cynet/parent_site_guid`. Audit: `state/cynet-write-audit.jsonl`. |
| `docs/SETUP.md` | Click-by-click setup for Entra, SharePoint, config and bot access |
| `.nojekyll` | Serve files as-is on GitHub Pages |

## Approval policy
No approval is needed when the requester is on **@alphacis.com** or is a **guest** in the tenant (Entra `#EXT#` UPN, or userType Guest). The requester is whoever queued the step (the app stores their e-mail in the step's `ApprovedBy`, which is not an approval), else the instance creator. The page then shows no approval box, `botctl set-status ... done` is allowed, and Grokbot runs Atera customer writes itself; the audit log records `approved_by`, `approval_source=auto-policy` and the reason, and the step notes carry the same line. Anyone else keeps the old approval tick. **Always held (tick needed):** Microsoft/software license purchases, report recipients, and any other Atera contact creation (the one exception: the main contact typed into **+ New client**, added with its new customer). Recurring invoicing (nc-2.5) follows the same auto-approval rule as the other Grokbot billing steps. **Never relaxed:** duplicate checks (name, domain, e-mail), no deletes, no address/ZIP/phone, no client e-mail (manual steps stay manual and are never queued), Cynet site name = exact Atera customer name. The policy domain list is `ONB_POLICY_DOMAINS` for the bot (default `alphacis.com`) and `policyDomains` in `config.js` (optional). Looking up Graph userType Guest needs the bot app to hold `User.Read.All`; without it `#EXT#` UPNs and the domain rule still work.

## Security
This repo is **public**. It contains no secrets, tokens or client data. Client progress lives only in SharePoint, behind Microsoft 365 sign-in. The bot's client secret and the Atera API key go in environment variables on the bot's machine only (see `docs/SETUP.md`); the browser code never contains or calls them. Greps (token names, Atera host, 32-hex strings) must find nothing in `index.html`, `app.js`, `config.js`, `catalog*.json`.

To change steps, edit `catalog.json`. Existing onboardings pick up guide-text changes automatically, because steps are matched by `id`.
