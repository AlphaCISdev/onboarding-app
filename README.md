# Alpha CIS Onboarding

**Live:** https://alphacisdev.github.io/onboarding-app/ · **Test mode (no sign-in, in-memory):** https://alphacisdev.github.io/onboarding-app/?mock=1

A static web app (GitHub Pages, no build step) for running onboardings with shared, live progress.

- **Four tracks:** New Client (MSP, 39 steps), New Employee (10), Software Setup (8) and Custom (2 starter steps, plus your own).
- **Multiple onboardings at once**, each with a progress bar, section checklists, click-by-click guides, owner tags (BOT, BOT+CLIENT, CLIENT, MANUAL), statuses (todo, in progress, needs input, done, skipped), shared notes, approvals and an activity log.
- **Queue for bot:** queue a step, a section or all bot steps. Grok Bot picks them up with `bot/botctl.py`, does the work and writes back the status and result.
- **Sign-in** with Microsoft 365 (MSAL, auth code + PKCE). **Shared state** lives in three SharePoint lists (`OnboardingInstances`, `OnboardingSteps`, `OnboardingEvents`) through Microsoft Graph. eTags prevent silent overwrites, and the app refreshes every 45 seconds. No app data is kept in the browser.
- Without configuration, the site shows a "Not configured yet" screen. `?mock=1` is always available for testing.

## Files
| File | Purpose |
|---|---|
| `index.html`, `styles.css`, `app.js` | The app |
| `config.js` | Tenant ID, client ID, SharePoint site and list names (placeholders until set up) |
| `catalog.json` | Track and step definitions: guides, bot methods and done criteria |
| `bot/botctl.py` | Bot CLI (app-only Graph): `health`, `list-queue`, `list-instances`, `show`, `set-status`, `note`, `create-instance` |
| `docs/SETUP.md` | Click-by-click setup for Entra, SharePoint, config and bot access |
| `.nojekyll` | Serve files as-is on GitHub Pages |

## Security
This repo is **public**. It contains no secrets, tokens or client data. Client progress lives only in SharePoint, behind Microsoft 365 sign-in. The bot's client secret goes in environment variables only (see `docs/SETUP.md`).

To change steps, edit `catalog.json`. Existing onboardings pick up guide-text changes automatically, because steps are matched by `id`.
