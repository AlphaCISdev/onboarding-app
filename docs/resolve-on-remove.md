# Resolve the Atera onboarding ticket when a client is removed from the tool

This is on the `resolve-on-remove` branch and is **not live**. The setting defaults to off. Do not merge or restart the watcher until Allen says to turn it on.

## What it does (when on)

- Keeps a local map at `/workspace/onboarding/state/ticket-map.json` of onboarding instance id → `{ticket id, client name, brand}`. The map is updated whenever a ticket is created or adopted, and backfilled from current instance notes. This part is harmless and already runs even while the setting is off.
- The + New client **Remove from tool** action writes a small `_removed` marker row (who, ticket id, client name) in OnboardingSteps before deleting the onboarding. It still never calls Atera, QuickBooks or Cynet.
- `botctl remove-instance` records the ticket on the map first (from the notes, or the map), then deletes the SharePoint rows. If the setting is on, it immediately posts the internal note and sets the ticket to Resolved.
- Each watcher loop: if the instances list loaded successfully and a mapped onboarding is truly gone (not just archived), it is treated as removed. Two consecutive successful polls are required, or one poll plus a `_removed` marker. Then, if the setting is on, it posts an internal note (`IsInternal` true, same `TechnicianId` as other comments), sets `TicketStatus` to Resolved, writes `atera-ticket-audit.jsonl`, and drops the entry from the map.
- Transient SharePoint errors do not count as removal and do not increment the absence count.
- Archived onboardings still in SharePoint: the ticket is left alone.
- Wording: `Removed from the onboarding tool by <who> on <date>. Ticket resolved.` The date is in America/New_York. If the guide did not record a name, the who is "a team member".

## How to make it live later

1. Confirm Allen wants it on.
2. Merge (or cherry-pick) the `resolve-on-remove` branch into `main` and push `main` (that publishes the guide).
   ```
   cd /workspace/onboarding/github-publish-ready
   git checkout main
   git pull --rebase
   git merge resolve-on-remove
   git push origin main
   ```
3. Copy the bot files into the running copy (do not skip this; the watcher runs from here):
   ```
   cp /workspace/onboarding/github-publish-ready/bot/{botctl.py,atera_ticket.py,atera_write.py,namematch.py} /workspace/onboarding-site/bot/
   ```
4. Turn the setting on in the bot env (add this line; do not print the file):
   ```
   ONB_RESOLVE_TICKET_ON_REMOVE=on
   ```
   in `/home/box/.config/onboarding/env`. The watcher re-reads the env each round, but a restart picks it up immediately.
5. Restart the customer watcher, flock-safe:
   ```
   touch /workspace/onboarding/state/watcher.stop
   pkill -f run-customer-watcher.sh
   sleep 2
   rm -f /workspace/onboarding/state/watcher.stop
   /workspace/onboarding/service/ensure-watcher.sh
   ```
   Confirm one process is running and the log shows a clean poll.
6. Hard-refresh the guide (`https://alphacisdev.github.io/onboarding-app/`, cache-bust `20261204b`).
7. No routine / runner-prompt change is required.

To leave the code on `main` but keep the behaviour off, skip step 4 (or set `ONB_RESOLVE_TICKET_ON_REMOVE=off`). The map is still maintained.
