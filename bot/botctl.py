#!/usr/bin/env python3
"""botctl - Grok Bot's command line for the Alpha CIS onboarding lists in SharePoint (app-only Microsoft Graph).

Env vars (never commit these):
  ONB_TENANT_ID      Entra tenant (directory) ID
  ONB_CLIENT_ID      bot app registration (client) ID
  ONB_CLIENT_SECRET  bot client secret
  ONB_SITE_ID        SharePoint site id, e.g. "contoso.sharepoint.com,<guid>,<guid>"
  ONB_LISTS          optional "instances,steps,events" list names (default OnboardingInstances,OnboardingSteps,OnboardingEvents)
  ONB_CATALOG        optional path or URL of catalog.json (default ../catalog.json, then the live site)
  ONB_CATALOG_LEGACY optional path or URL of catalog-legacy.json (default: next to catalog.json). It holds the old 39-step
                     definitions so onboardings created before the 24-step redesign (e.g. grok-test-g425x) keep working.

Approval policy (NB-7, Allen's decision): a step proceeds with NO approval when its requester is on @alphacis.com (env ONB_POLICY_DOMAINS,
comma-separated, default alphacis.com) or is a guest in the tenant ('#EXT#' UPN, or Graph userType Guest when the bot app may read users).
The requester is, in order: the e-mail the app stored in the step's ApprovedBy when someone queued it, the instance creator's e-mail (SharePoint created-by),
the 'Requested by:' line of a New customer request. An unknown or other requester keeps the old gate (the Approved tick). Steps marked `hold` in the
catalog (purchases, report recipients, contact creation) always keep the tick. Duplicate checks, no deletes, no address/ZIP/phone,
manual (client e-mail) steps and the Cynet name rule are NOT part of the policy and are never relaxed. When the policy lets a gated step run, the
decision (requester + reason) is written to the activity log only (never to the step notes, and it never changes the step status).

Rules enforced here (the web app enforces the same):
  * Manual steps (every client email: nc-1.1, nc-1.2, nc-4.access, nc-4.1, and the old nc-4.9/nc-4.10) are never queued and never
    started by the bot, even if an old row still says BOT. list-queue skips them; set-status refuses to queue them.
  * A gate still applies (gate_required=true) only for held steps (purchases, report recipients, contact creation) and for requesters the
    policy does not cover. Such a step cannot be set to done/completed unless Approved is ticked on the row.
  * list-queue flags blocked steps (waiting_on lists earlier catalog steps that are not done, N/A, or a partial agent check). Do not start a blocked step.
  * Steps run in strict catalog / guide-section order on each track: a step is runnable only when every earlier step in
    that track's catalog (the order the guide lists them) is done, skipped/N-A, or a partial agent check (nc-4.2 or
    nc-3.agents only). The next section never starts until every step in the current section is complete under that rule.
    CYNET PUSH SWITCHES: ONB_CYNET_PUSH=off in the env file is the master kill switch (overrides every client). Each client also has a toggle
    'Grokbot pushes Cynet: On/Off' (instance note line; DEFAULT OFF; `cynet-push INSTANCE on|off`). Grokbot pushes (nc-3.3) only for a client whose toggle is On while
    the master switch is on; otherwise nc-3.3 is manual: one checklist box per Atera machine, never queued, never pushed (cynet-targets refuses). nc-3.1 (group + install script file) still runs.
    EXCEPTION (Allen, Dec 8 2026): the Cynet track (nc-3.1 group + token + install script, nc-3.3 push to the machines Atera shows for that
    client, nc-3.agents check) runs anytime: it waits only for the Atera customer link and for its own earlier Cynet step (nc-3.3 also needs
    at least one Atera agent), and no other step waits on it (nc-3.2 still needs nc-3.1). auto-queue queues it in parallel with the main track.
    This replaces depends for gating; depends is kept as information only. auto-queue queues only the single next step,
    and only if it is a Grokbot step. A Team/manual step blocks later bot steps. Steps already marked done or (for the
    two agent checks) partially complete out of order stay that way. set-status refuses `partial` on any other step.
    Agent re-checks are done by the customer watcher while someone has the guide open, not by auto-queue or the Grok runner.

Commands:
  health
  list-queue [--all]                       queued bot steps (--all adds running); manual steps are skipped, blocked ones flagged
  list-instances [--archived]
  show INSTANCE_ID
  set-status INSTANCE_ID STEP_ID [--status todo|in_progress|needs_input|partial|done|skipped]
             [--queue queued|running|completed|failed|none] [--result TEXT | --result-file PATH]
                                            done is refused while any catalog checklist item is still open (neither Done
                                            nor N/A). N/A (skipped) items are satisfied and do not block the parent step.
  checklist INSTANCE_ID STEP_ID ITEM_ID --status done|skipped|todo
                                            set one checklist sub-item (stored in the step's Detail JSON). skipped = N/A.
  note INSTANCE_ID STEP_ID|- TEXT           append a timestamped note ("-" = instance notes)
  create-instance --name NAME --track new-client|new-employee|software-setup|custom [--atera ID] [--brand "Alpha CIS"|"Best Fit IT"]
                                            --brand stores 'Company / brand: <name>' in the instance notes (default Alpha CIS). A Best Fit IT client has its QuickBooks
                                            and billing steps (nc-2.1, nc-2.invoice, nc-2.5) marked N/A by auto-queue, and its ticket goes under Best Fit IT (#263) with Daniel.
  archive INSTANCE                          mark an onboarding archived (not deleted); list-queue skips it
  process-customer-requests [--dry-run] [--max N]
                                            'New customer' requests made in the app (instance AteraCustomerId = pending_atera): for each one,
                                            run atera_write.py customer-create (duplicate check by name/domain first; a duplicate creates and
                                            changes NOTHING and the request becomes needs_review), verify the new customer with a GET, then write the
                                            Atera id back (or needs_review / needs_input / atera_error) with a note. A request with no
                                            main contact name or email is marked needs_input ('Main contact name and email are required')
                                            and the customer is not created. The authenticated submission is the approval:
                                            the submitter's e-mail is recorded as approved_by in the atera_write audit log. Creates no steps, queues
                                            nothing, adds no address/ZIP/phone. Then it adds the request's main contact (the name and e-mail
                                            typed into "+ New client") to the new customer as its contact person. Adding a contact must NEVER
                                            make Atera e-mail the client (Allen, 2026-12-11): atera_write refuses a real contact-create unless
                                            ONB_ATERA_NEW_CONTACT_EMAIL_OFF=1 (a person verified Atera's 'Send email to new contact' is OFF),
                                            and then the contact is noted as not added; a contact problem never undoes the customer. --dry-run only reports.
  directory-refresh [--force] [--dry-run]  rebuild the read-only Atera name cache (_name-directory rows in OnboardingSteps) the + New client form reads; the watcher does this every 10 minutes
  existing-record INSTANCE --system atera|quickbooks|cynet [--step S] [--candidates JSON] [--apply]
                                            does this customer already exist in that system (live data; same normalised name / domain / linked id)? Prints decision
                                            link | ambiguous | create. --apply: link -> step done 'Existing <System> record #id linked'; ambiguous -> needs_input. QuickBooks:
                                            pass the customers you found with the connector as --candidates '[{"id":..,"name":..}]'. Never creates anything.
  remove-instance INSTANCE --confirm "<exact name>" [--dry-run]
                                            delete one onboarding (instance row + its steps and events) from THIS TOOL only; never touches Atera, QuickBooks, Cynet or tickets. Audited in state/remove-instance-audit.jsonl.
  backfill-auto-run [--dry-run]            turn Auto-run on for every active (non-archived) onboarding that has it off (missing already means on)
  auto-queue [--dry-run]                   queue the single next Grokbot work step per onboarding (every earlier catalog step done,
                                            N/A, or a partial agent check, status todo, Auto-run on, not paused) on active, non-archived
                                            onboardings. A later section is not queued while the current section is incomplete.
                                            A partial nc-4.2 or nc-3.agents counts as complete for gating and does not
                                            block later steps, but is not re-queued; the customer watcher recounts agents
                                            while someone has the guide open. The requester is the instance creator (auto-policy).
                                            Never queues manual or email steps, never jumps ahead of a Team step, and never
                                            re-queues failed steps. Held steps (purchases, report recipients, contact writes)
                                            and requesters the policy does not cover are set to needs_input until Approved is
                                            ticked in the app (or the step is marked N/A); auto-queue then starts the step on
                                            its own — a person does not re-queue it. --dry-run reports and changes nothing.
  watch-customer-requests [--every 60] [--max 5] [--dry-run]
                                            keep running: do process-customer-requests, then auto-queue, then check-agents, every N
                                            seconds (minimum 30), so a customer made with "+ New client" is created in Atera within
                                            about a minute and ready Grokbot steps are queued promptly (it only sets flags). Agent
                                            checks run only for onboardings someone has open in the guide (or after Refresh).
                                            Prints one JSON line per run that found work, and keeps going after errors (logged,
                                            retried next round). Run it as a service on the bot's machine (docs/SETUP.md, 6e).
  check-agents [--instance ID] [--dry-run]  recount Atera/Cynet for open agent-check steps on onboardings viewed in the last
                                            ~3 minutes, or with a Refresh that is newer than the last check. Throttled to at
                                            most once every 2 minutes per instance unless Refresh was clicked. Writes the
                                            machine list (--write-detail) and applies recommended status (partial -> done when
                                            the count reaches expected). --dry-run reports and changes nothing.
  ticket-sync [INSTANCE] [--dry-run]       Atera onboarding ticket (bot/atera_ticket.py). For each active new-client onboarding whose Atera customer exists
                                            (or just INSTANCE): create ONE internal ticket 'Onboarding - <Client name>' on that customer (idempotent: the ticket id
                                            is kept in the instance Notes, and an existing ticket with that title is adopted), post an INTERNAL comment for every
                                            step status change since the last sync ('[Step 7/25] <title>: Done by Grok Bot'), and resolve the ticket with a summary
                                            comment once every step is Done or N/A. Never e-mails the client: comments are technician-only (IsInternal=true) and
                                            the ticket's requester is an internal @alphacis.com contact on the customer, never a client contact; with no such
                                            contact it waits (action waiting_internal_contact). auto-queue runs this on every pass and set-status runs it for the
                                            changed onboarding. --dry-run reads Atera, writes nothing, and prints the exact payloads. ONB_ATERA_TICKETS=off disables it.
  policy-check EMAIL                        who the auto-approval policy covers (domain / guest); read-only
  catalog-info [--track new-client]        offline: step list (owner, manual, gate, depends) and the old-id -> new-id map; needs no env vars
  agent-rollout INSTANCE [--step nc-4.2|nc-3.agents] [--write-detail]
                                            by default read-only: count Atera agents (nc-4.2) and/or Cynet endpoints
                                            (nc-3.agents) against Machines supported, and collect a per-machine list
                                            (Atera + Cynet, matched by normalized hostname). Cynet hosts come from the
                                            group named exactly the Atera customer name, inside the AlphaCIS Clients
                                            site (cynet_api.py group_hosts / group_endpoint_count; 'unknown' if missing).
                                            Prints recommended status (waiting / partial / done), the result line
                                            'Atera x/N' or 'Cynet y/N', and machines[] (name, atera, cynet, online,
                                            last_seen; no secrets, tokens, or IPs). Honors
                                            /workspace/onboarding/state/test-proxies.json (TEST only, read-only stand-in
                                            agents; never moves or retags them). Does not change Status, queue, or
                                            BotResult unless --apply-status is also passed. --write-detail merges machines
                                            and checked_at into the Detail JSON of both nc-4.2 and nc-3.agents (preserving
                                            any checklist), even when the recommended status has not changed, so the guide
                                            table stays current. --apply-status (used by the customer watcher) also sets
                                            Status/BotResult: a partial step becomes done when the count reaches expected.
  cynet-targets INSTANCE                   read-only: the machines Atera shows under this instance's Atera customer id that are not yet in its Cynet group
                                            (the nc-3.3 deployment targets). Refuses (ok=false) when the Atera customer name does not match the instance name.
                                            Machines pushed to in the last 12 hours are left out (recently_pushed); --mark-pushed records the returned targets after the install was dispatched.
  cynet-finish INSTANCE [--apply]          nc-3.1 completion: confirm the Cynet group (exact Atera name), generate its install command into the box-only secrets file (never printed,
                                            whatever the push mode), then with --apply mark nc-3.1 done 'Group #id; install script ready'. No Atera 'Cynet Token' field.
  atera-data-apply INSTANCE [--found '[{"name":..,"username":..}]'] [--attachments N] | --fail REASON   NB-44 nc-3.data: after the runner read the customer's Atera Passwords tab (Name + Username only, never
                                            the password column), tick the matching password items (keyword map), set partial/done, write counts only. --dry-run shows the match.
  atera-data-sync [--instance ID] [--dry-run] [--fresh]   tick Contacts from the Atera API (at least one contact) and fill a blank main-contact line from it and keep nc-3.data's status in line with its checklist (the watcher does this each round)
  atera-verify [--instance ID] [--apply] [--browser-file F]   check every step / checklist item that Atera can verify (customer, contacts, agents, and
                                            Passwords/Attachments from a browser-pass file) and, with --apply, mark verified ones complete. Dry run by default.
                                            One Atera read per place (customers, contacts, agents, tickets) per run. Never waits on nc-3.handoff, never unticks, never touches Cynet.
  atera-data-queue [--dry-run] [--any-hour]   queue the browser check: every 6 h (business hours) per active unfinished client, max 2 per round (auto-queue does this too)
  cynet-push-done INSTANCE [--machine M ...] [--fail REASON]   after an ON-DEMAND push (Detail.push_request written by the guide's Push Cynet now button): record the dispatched machines as pushed,
                                            clear the request, queue 'completed' (or 'failed' with --fail). Checklist boxes tick later, after the Cynet check-in.
  cynet-push INSTANCE on|off               set the client toggle "Grokbot pushes Cynet" (default off; ONB_CYNET_PUSH=off overrides all)
  cynet-manual-sync [--instance ID] [--dry-run]  keep nc-3.3 per-machine checkboxes current for clients where the push is off
  cynet-retrigger [--instance ID] [--dry-run]
                                            re-open nc-3.3 / nc-3.agents (done -> todo) when Atera shows machines not in the client's Cynet group (new agents after the
                                            first push). For the hourly Atera discovery. Never deploys itself; auto-queue then queues nc-3.3.
  inventory INSTANCE                       read-only: inventory table from Atera (or a TEST proxy agent). No scripts, no secrets.
  network INSTANCE                         read-only: network facts visible on the Atera (or TEST proxy) agent. No scans, no installs.
  sync-steps [--instance ID] [--dry-run]   add any catalog steps missing from existing (non-archived, non-legacy)
                                            onboardings, as todo. Also repairs Sort (guide_order) and Title from the catalog
                                            on existing non-custom rows; never changes Status, queue or result. --instance limits to one.
  find-it-document INSTANCE                read-only: list Atera tickets for the instance's customer created after the
                                            instance date whose title contains "IT Information Document" and that have an
                                            attachment. Downloads the newest file to /workspace/onboarding/state/docs/<instance>/
                                            when the Atera API returns a downloadable URL; otherwise returns the ticket id and
                                            link so the runner can open it in the signed-in Atera browser. If nothing is found,
                                            prints found=false, waiting=true (leave the step queued; do not set needs_input).
                                            Never prints the Atera token or attachment download URLs.
Output is JSON. Requires: pip install requests
"""
import argparse, base64, datetime, gzip, hashlib, json, os, pathlib, random, re, string, sys, time, io, contextlib
import requests

GRAPH = 'https://graph.microsoft.com/v1.0'
WHO = 'Grok Bot'
STATUSES = ['todo', 'in_progress', 'needs_input', 'partial', 'done', 'skipped']
COMPLETE = ('done', 'skipped')  # N/A. A partial agent check (PARTIAL_OK_STEPS only) also counts as complete.
PARTIAL_OK_STEPS = ('nc-4.2', 'nc-3.agents')
# NB-44 (Dec 11 2026): nc-3.data 'Confirm client data is in Atera (contacts and passwords)'. A checklist check like the agent checks: PARTIAL while some items are
# ticked (counts as complete for ordering), DONE when every item is ticked or N/A. It runs in PARALLEL: it waits only for the Atera link, no later step or section waits on it.
# Unlike the agent counts it is queued (button in the guide, or automatically at most every 6 h per unfinished active client in business hours) because the Passwords tab needs the box browser.
DATA_CHECK_STEP = 'nc-3.data'
PARTIAL_COMPLETE = PARTIAL_OK_STEPS + (DATA_CHECK_STEP,)
# Allen, Dec 8 2026: the Cynet track (create the client's group + token + install script, push Cynet to the machines Atera shows for that client,
# then the Cynet check-in count) runs ANYTIME: it does not wait for earlier steps or sections, and later steps do not wait for it. It keeps its own
# internal order (CYNET_AFTER) and needs only the Atera customer link. nc-3.2 (M365 integration) stays in the normal guide order but also needs the group.
CYNET_TRACK = ('nc-3.1', 'nc-3.3', 'nc-3.agents')
CYNET_AFTER = {'nc-3.3': ('nc-3.1',), 'nc-3.agents': ('nc-3.3',)}
MAIN_AFTER_CYNET = {'nc-3.2': ('nc-3.1',)}
CYNET_QUEUEABLE = ('nc-3.1', 'nc-3.3')   # nc-3.agents is a watcher-only check, never queued
CYNET_PUSH_STEP = 'nc-3.3'


# ---------- Cynet only for clients that are NOT Best Fit IT (Allen, Dec 16 2026, 3:36 PM ET) ----------
# Best Fit IT = the instance note line 'Company / brand: Best Fit IT' (latest wins, brand_of(); no line = Alpha CIS = not Best Fit IT).
# For Best Fit IT clients the Cynet step rows stay in SharePoint untouched but are ignored, exactly as after the Dec 16 removal (31eaa52).
# Every other client, including ones added later, uses its Cynet rows and Cynet commands again. Must match cynetHiddenFor / CYNET_STEPS in app.js.
CYNET_STEP_IDS = ('nc-3.1', 'nc-3.2', 'nc-3.3', 'nc-3.agents', 'nc-6.2', 'ne-7')
_BRAND_RE_EARLY = re.compile(r'^[ \t]*(?:\[\d{4}-\d{2}-\d{2}T[^\]\n]*Z [^\]\n]*\][ \t]*)?Company / brand:[ \t]*(Alpha CIS|Best Fit IT)[ \t]*\r?$', re.I | re.M)   # whole selector line only
def cynet_hidden(i):
    last = 'Alpha CIS'
    for m in _BRAND_RE_EARLY.finditer((i or {}).get('Notes') or ''):
        last = 'Best Fit IT' if m.group(1).lower() == 'best fit it' else 'Alpha CIS'
    return last == 'Best Fit IT'
_INST_CACHE = {'g': None, 'map': None}
def _inst_map(g):
    if _INST_CACHE['g'] is not g or _INST_CACHE['map'] is None:
        try: _INST_CACHE.update(g=g, map={x.get('OnbInstanceId'): x for x in g.items('instances')})
        except Exception: return {}
    return _INST_CACHE['map']
def drop_cynet_rows(g, rows, insts=None):
    """Drop Cynet step rows that belong to a Best Fit IT client (list of step rows, or {instance: {step: row}})."""
    im = insts if insts is not None else _inst_map(g)
    if isinstance(rows, dict):
        return {k: ({sid: r for sid, r in (v or {}).items() if sid not in CYNET_STEP_IDS} if cynet_hidden(im.get(k)) else v) for k, v in rows.items()}
    return [r for r in rows if not (r.get('StepId') in CYNET_STEP_IDS and cynet_hidden(im.get(r.get('OnbInstanceId'))))]
def refuse_if_bestfit(g, iid, what):
    if iid and cynet_hidden(instance(g, iid)):
        raise SystemExit(f'refused: {what} is Cynet work, and Cynet is removed from the onboarding tool for Best Fit IT clients (Allen, Dec 16 2026). Nothing was changed.')
CYNET_PUSH_RE = re.compile(r'Grokbot pushes Cynet:\s*(on|off)\b', re.I)
CYNET_SETTINGS_ID = '_settings'   # steps-list row the guide reads to show the master switch (like '_name-directory'); instance loops ignore it
ATERA_LINK_STEP = 'nc-1.3'
# Waiting checks: poll external/manual input. Auto-queue never queues these; the customer watcher
# runs them only while someone has the guide open (or after Refresh). The Grok runner must not
# re-check them in the background. Agent partials still count as complete for gating.
VIEW_GATED_STEPS = ('nc-4.2', 'nc-3.agents', 'nc-3.handoff')
QSTATES = ['queued', 'running', 'completed', 'failed', 'paused']
BOT_TAGS = ('BOT', 'BOT+CLIENT')
LIVE_CATALOG = 'https://alphacisdev.github.io/onboarding-app/catalog.json'
# Schema column names (same as SCHEMA in app.js). SharePoint may store a column under a different internal name or
# casing, so at startup each one is resolved to its real internal name (Graph columnDefinition.name); ALTS are fallbacks.
SCHEMA = {
    'instances': ['OnbInstanceId', 'Track', 'AteraCustomerId', 'Notes', 'Archived', 'CreatedByName', 'CreatedAtIso', 'UpdatedByName', 'UpdatedAtIso'],
    'steps': ['OnbInstanceId', 'StepId', 'Sort', 'Section', 'StepGroup', 'Tag', 'Auto', 'ApprovalRequired', 'Approved', 'ApprovedBy', 'Status', 'StatusBy',
              'StatusAtIso', 'BotQueue', 'BotResult', 'Notes', 'IsCustom', 'Detail', 'UpdatedByName', 'UpdatedAtIso'],
    'events': ['OnbInstanceId', 'StepId', 'Who', 'TsIso'],
}
ALTS = {'OnbInstanceId': ['OnbKey']}


def match_col(cols, n):
    lc = n.lower(); w = [c for c in cols if not c.get('readOnly')]
    for c in cols:
        if c.get('name') == n and not c.get('readOnly'): return c
    for pred in (lambda c: (c.get('name') or '').lower() == lc,
                 lambda c: not c.get('hidden') and (c.get('displayName') or '').lower() == lc,
                 lambda c: (c.get('displayName') or '').lower() == lc):
        for c in w:
            if pred(c): return c
    return None


def env(k):
    v = os.environ.get(k)
    if not v: sys.exit(f'missing env var {k}')
    return v


def now(): return datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds').replace('+00:00', 'Z')


class Graph:
    def __init__(self):
        self.tenant, self.cid, self.secret, self.site = env('ONB_TENANT_ID'), env('ONB_CLIENT_ID'), env('ONB_CLIENT_SECRET'), env('ONB_SITE_ID')
        names = (os.environ.get('ONB_LISTS') or 'OnboardingInstances,OnboardingSteps,OnboardingEvents').split(',')
        self.names = dict(zip(('instances', 'steps', 'events'), [n.strip() for n in names]))
        self.s = requests.Session(); self.tok = None; self.exp = 0; self.lists = {}; self.cols = {}

    def token(self):
        if self.tok and time.time() < self.exp - 120: return self.tok
        r = requests.post(f'https://login.microsoftonline.com/{self.tenant}/oauth2/v2.0/token', timeout=30, data={
            'grant_type': 'client_credentials', 'client_id': self.cid, 'client_secret': self.secret, 'scope': 'https://graph.microsoft.com/.default'})
        if r.status_code != 200: sys.exit(f'token error {r.status_code}: {r.text[:300]}')
        j = r.json(); self.tok = j['access_token']; self.exp = time.time() + int(j.get('expires_in', 3600)); return self.tok

    def req(self, method, path, body=None, etag=None):
        h = {'Authorization': 'Bearer ' + self.token(), 'Accept': 'application/json', 'Prefer': 'HonorNonIndexedQueriesWarningMayFailRandomly'}
        if etag: h['If-Match'] = etag
        for attempt in range(4):
            r = self.s.request(method, path if path.startswith('http') else GRAPH + path, headers=h, json=body, timeout=60)
            if r.status_code in (429, 503, 504):
                time.sleep(int(r.headers.get('Retry-After', 2 ** attempt))); continue
            break
        if r.status_code == 412: raise Conflict()
        if r.status_code == 204: return None
        if not r.ok: raise RuntimeError(f'{method} {path} -> {r.status_code}: {r.text[:400]}')
        return r.json()

    def all(self, path):
        out, nxt = [], path
        while nxt:
            j = self.req('GET', nxt); out += j.get('value', []); nxt = j.get('@odata.nextLink')
        return out

    def resolve(self):
        if self.lists: return self.lists
        for l in self.all(f'/sites/{self.site}/lists?$select=id,displayName,name'):
            for k, n in self.names.items():
                if l['displayName'] == n or l.get('name') == n: self.lists[k] = l['id']
        missing = [self.names[k] for k in self.names if k not in self.lists]
        if missing: raise RuntimeError('missing lists: ' + ', '.join(missing) + ' (an admin clicks Admin > Create lists in the web app)')
        bad = []
        for k, lid in self.lists.items():
            cols = self.all(f'/sites/{self.site}/lists/{lid}/columns?$select=id,name,displayName,hidden,readOnly,indexed')
            self.cols[k] = {}
            for n in SCHEMA[k]:
                c = next((x for x in (match_col(cols, m) for m in [n] + ALTS.get(n, [])) if x), None)
                if c: self.cols[k][n] = c['name']
                else: bad.append(f'{self.names[k]}.{n}')
        if bad: raise RuntimeError('missing columns: ' + ', '.join(bad) + ' (an admin clicks Admin > Create lists in the web app)')
        return self.lists

    def col(self, kind, n): self.resolve(); return self.cols.get(kind, {}).get(n, n)

    def tf(self, kind, fields):   # schema names -> real internal names
        return {self.col(kind, k): v for k, v in fields.items()}

    def ff(self, kind, flt):      # rewrite fields/<schema name> in a $filter
        return re.sub(r'fields/([A-Za-z_][A-Za-z0-9_]*)', lambda m: 'fields/' + self.col(kind, m.group(1)), flt)

    def back(self, kind, fields):  # real internal names -> schema names
        rev = {v: k for k, v in self.cols.get(kind, {}).items() if v != k}
        return {rev.get(k, k): v for k, v in fields.items()}

    def lp(self, kind): return f'/sites/{self.site}/lists/{self.resolve()[kind]}'

    def items(self, kind, flt=None):
        if flt: flt = self.ff(kind, flt)
        q = '?$expand=fields&$top=999' + (f'&$filter={requests.utils.quote(flt)}' if flt else '')
        return [dict(self.back(kind, i['fields']), _id=i['id'], _etag=i.get('eTag') or i['fields'].get('@odata.etag'),
                     _created_by_email=((i.get('createdBy') or {}).get('user') or {}).get('email') or '') for i in self.all(self.lp(kind) + '/items' + q)]

    def create(self, kind, fields): return self.req('POST', self.lp(kind) + '/items', {'fields': self.tf(kind, fields)})

    def delete(self, kind, item): return self.req('DELETE', self.lp(kind) + f"/items/{item['_id']}")

    def update(self, kind, item, fields): return self.req('PATCH', self.lp(kind) + f"/items/{item['_id']}/fields", self.tf(kind, fields), etag=item['_etag'])


class Conflict(Exception): pass


def q(v): return "'" + str(v).replace("'", "''") + "'"


def catalog():
    src = os.environ.get('ONB_CATALOG') or str(pathlib.Path(__file__).resolve().parent.parent / 'catalog.json')
    if src.startswith('http'): return requests.get(src, timeout=30).json()
    if pathlib.Path(src).exists(): return json.loads(pathlib.Path(src).read_text())
    return requests.get(LIVE_CATALOG, timeout=30).json()


def legacy_catalog():
    src = os.environ.get('ONB_CATALOG_LEGACY')
    if not src:
        base = os.environ.get('ONB_CATALOG') or str(pathlib.Path(__file__).resolve().parent.parent / 'catalog.json')
        src = base.rsplit('/', 1)[0] + '/catalog-legacy.json' if base.startswith('http') else str(pathlib.Path(base).with_name('catalog-legacy.json'))
    try:
        if src.startswith('http'):
            r = requests.get(src, timeout=30); return r.json() if r.ok else {'tracks': {}}
        if pathlib.Path(src).exists(): return json.loads(pathlib.Path(src).read_text())
    except Exception as e:
        print(f'warning: could not load legacy catalog: {e}', file=sys.stderr)
    return {'tracks': {}}


def find_def(cat, leg, track, sid):
    """New catalog first, then the frozen legacy catalog. Returns (definition, source)."""
    for name, c in (('catalog', cat), ('legacy', leg)):
        d = next((x for x in (c or {}).get('tracks', {}).get(track, {}).get('steps', []) if x['id'] == sid), None)
        if d: return d, name
    return {}, 'unknown'


def instance(g, iid):
    r = g.items('instances', f'fields/OnbInstanceId eq {q(iid)}')
    if not r: raise SystemExit(f'no instance {iid}')
    return r[0]


def steps_of_raw(g, iid): return sorted(g.items('steps', f'fields/OnbInstanceId eq {q(iid)}'), key=lambda s: (s.get('Sort') or 0, s.get('StepId') or ''))
def steps_of(g, iid): return drop_cynet_rows(g, sorted(g.items('steps', f'fields/OnbInstanceId eq {q(iid)}'), key=lambda s: (s.get('Sort') or 0, s.get('StepId') or '')))


def step(g, iid, sid):
    r = g.items('steps', f'fields/OnbInstanceId eq {q(iid)} and fields/StepId eq {q(sid)}')
    if not r: raise SystemExit(f'no step {sid} in {iid}')
    return r[0]


def event(g, iid, sid, what):
    g.create('events', {'Title': what[:250], 'OnbInstanceId': iid, 'StepId': sid or '', 'Who': WHO, 'TsIso': now()})


def with_retry(fn, tries=3):
    for i in range(tries):
        try: return fn()
        except Conflict:
            if i == tries - 1: raise SystemExit('conflict: item kept changing, try again')
            time.sleep(1)


def progress(st, inst=None):   # N/A (skipped) left out of the percentage. A partial step counts as half (clearer than 100% while still partial).
    tot = len(st); na = sum(1 for s in st if s.get('Status') == 'skipped')
    done = sum(1 for s in st if s.get('Status') == 'done')
    partial = sum(1 for s in st if s.get('Status') == 'partial')
    app = tot - na
    units = done + 0.5 * partial
    out = {'total': tot, 'applicable': app, 'done': done, 'partial': partial, 'na': na,
            'complete': done + na + partial, 'percent': round(100 * units / app) if app else 0}
    if inst is not None:   # per accomplishment (Allen, Dec 16 2026, 5:19 PM ET); same rule as accomplishments() in app.js
        a = accomplishments(st, inst)
        out['steps'] = {'total': tot, 'applicable': app, 'done': done, 'partial': partial, 'na': na}
        out.update(a)
        out['percent'] = int(100 * a['done'] / a['applicable'] + 0.5) if a['applicable'] else 0   # half up, like Math.round
    return out


def accomplishments(st, inst):
    """Count per accomplishment: every checklist line is one, a step without a checklist is one, N/A is left out (an N/A step and its lines,
    and an N/A line). A done step counts all its lines as done; a partial step counts by its ticked lines; a partial step with no checklist counts 0 of 1.
    Cynet rows of Best Fit IT clients are already dropped by drop_cynet_rows before this is called."""
    cat, leg = catalog(), legacy_catalog()
    total = na = done = 0
    for s in st:
        status = s.get('Status') or 'todo'
        items = checklist_def(detail(cat, inst.get('Track'), s, leg), s, inst)
        if not items:
            if status == 'skipped': na += 1; continue
            total += 1
            if status == 'done': done += 1
            continue
        if status == 'skipped':
            na += len(items); continue
        cs = checklist_state_map(s)
        for it in items:
            if cs.get(it['id']) == 'skipped': na += 1; continue
            total += 1
            if status == 'done' or cs.get(it['id']) == 'done': done += 1
    return {'total': total + na, 'applicable': total, 'done': done, 'na': na}


def detail(cat, track, s, leg=None):
    if s.get('IsCustom') and s.get('Detail'):
        try: return json.loads(s['Detail'])
        except Exception: return {}
    return find_def(cat, leg, track, s.get('StepId'))[0]


def parse_detail_obj(s):
    raw = s.get('Detail') if isinstance(s, dict) else None
    if raw is None or raw == '':
        return {}
    if isinstance(raw, dict):
        return dict(raw)
    try:
        obj = json.loads(raw)
        return obj if isinstance(obj, dict) else {}
    except Exception:
        return {}


def checklist_def(d, s=None, i=None):
    """Catalog checklist items plus per-instance items kept in the step's Detail JSON as 'checklist_items' (Cynet manual install: one per Atera machine)."""
    items = (d or {}).get('checklist') or []
    if not isinstance(items, list):
        items = []
    extra = parse_detail_obj(s).get('checklist_items') if (s and (i is None or cynet_manual(i))) else None   # per-machine boxes apply only while the install is manual
    items = list(items) + (extra if isinstance(extra, list) else [])
    return [it for it in items if isinstance(it, dict) and it.get('id') and it.get('label')]


def checklist_state_map(s):
    ch = parse_detail_obj(s).get('checklist') or {}
    return ch if isinstance(ch, dict) else {}


def checklist_open_items(d, s, i=None):
    st = checklist_state_map(s)
    return [it for it in checklist_def(d, s, i) if st.get(it['id']) not in ('done', 'skipped')]


def checklist_info(d, s, i=None):
    items = checklist_def(d, s, i)
    if not items:
        return None
    st = checklist_state_map(s)
    open_ids = [it['id'] for it in items if st.get(it['id']) not in ('done', 'skipped')]
    return {'items': [{'id': it['id'], 'label': it['label'], 'group': it.get('group') or '', 'status': st.get(it['id']) or 'todo'} for it in items],
            'open': open_ids, 'satisfied': len(items) - len(open_ids), 'total': len(items)}


def apply_checklist_status(s, item_id, status):
    obj = parse_detail_obj(s)
    ch = dict(obj['checklist']) if isinstance(obj.get('checklist'), dict) else {}
    if status == 'todo':
        ch.pop(item_id, None)
    else:
        ch[item_id] = status
    obj['checklist'] = ch
    return json.dumps(obj, ensure_ascii=False)


def is_manual(s, d):
    """True for steps a person must do (all client emails): catalog says manual_only/lock_tag, or the effective tag is not a bot tag."""
    if d.get('manual_only'): return True
    tag = d['tag'] if d.get('lock_tag') and d.get('tag') else s.get('Tag')
    return tag not in BOT_TAGS


def needs_gate(s, d, manual): return (not manual) and bool(s.get('ApprovalRequired') or d.get('approval'))   # gated in the catalog (static)

EMAIL_RE = re.compile(r'^[^@\s]+@[^@\s]+\.[^@\s]+$')
_POL = {}


def policy(email, g=None):
    """Auto-approval policy: {'ok': bool, 'why': str}. @alphacis.com (or ONB_POLICY_DOMAINS) or a guest of the tenant."""
    e = (email or '').strip().lower()
    if not e or not EMAIL_RE.match(e): return {'ok': False, 'why': 'no requester e-mail'}
    if e in _POL: return _POL[e]
    doms = [x.strip().lower() for x in (os.environ.get('ONB_POLICY_DOMAINS') or 'alphacis.com').split(',') if x.strip()]
    if '#ext#' in e: r = {'ok': True, 'why': 'guest account (#EXT#)'}
    elif e.rsplit('@', 1)[-1] in doms: r = {'ok': True, 'why': 'domain @' + e.rsplit('@', 1)[-1]}
    else:
        r = {'ok': False, 'why': f'{e} is not on {", ".join("@" + x for x in doms)} and no guest account was found'}
        if g is not None:   # best effort: needs the Graph User.Read.All application permission; a failure just means "not a guest"
            try:
                flt = requests.utils.quote(f"mail eq '{e}' or userPrincipalName eq '{e}'")
                for u in (g.req('GET', f'/users?$filter={flt}&$select=userType,userPrincipalName') or {}).get('value', []):
                    if (u.get('userType') or '').lower() == 'guest': r = {'ok': True, 'why': 'guest user (Entra userType Guest)'}
            except Exception: pass
    _POL[e] = r; return r


def requester(i, s=None):
    """E-mail of whoever asked for this: the step's queuer (the app stores it in ApprovedBy), else the instance creator, else the New customer request note."""
    for c in ((s or {}).get('ApprovedBy'), (i or {}).get('_created_by_email'), parse_request((i or {}).get('Notes')).get('Requested by')):
        c = (c or '').strip()
        if EMAIL_RE.match(c): return c.lower()
    return ''


def gate_info(g, i, s, d, man, cat=None):
    """Does the old approval gate still apply to this step for this requester? (hold = never covered by the policy)"""
    if not needs_gate(s, d, man): return {'gated': False, 'gate': False, 'hold': False, 'requester': '', 'auto_policy': ''}
    hold = bool(d.get('hold'))
    if not hold and cat is not None and d.get('merged_into'):   # an old 39-step row: look at the step that replaced it
        hold = bool(find_def(cat, None, i.get('Track'), d['merged_into'])[0].get('hold'))
    req = requester(i, s); pol = policy(req, g)
    auto = pol['ok'] and not hold
    return {'gated': True, 'gate': not auto, 'hold': hold, 'requester': req, 'auto_policy': (f'{req} ({pol["why"]})' if auto else '')}


# New Client guide order (the 8-stage order the app displays). Sequential gating uses this, not the
# order of objects in catalog.json, and not `depends` (depends stays on the catalog as information only).
NEW_CLIENT_GUIDE_ORDER = [
    'nc-1.1', 'nc-1.2', 'nc-4.access',
    'nc-2.1', 'nc-1.3', 'nc-1.4', 'nc-3.handoff', 'nc-3.6', 'nc-3.data',
    'nc-2.invoice', 'nc-2.5',
    'nc-4.1', 'nc-4.2', 'nc-4.robin', 'nc-4.12',
    'nc-3.1', 'nc-3.2', 'nc-3.3', 'nc-3.agents',
    'nc-4.inventory', 'nc-4.network', 'nc-4.docs',
    'nc-5.1', 'nc-5.2', 'nc-5.3', 'nc-5.voip',
    'nc-6.reports',
]

# Must match NC_STAGES in app.js. A later section must not start until every step in earlier sections is complete.
NEW_CLIENT_STAGES = [
    ('intake', ('nc-1.1', 'nc-1.2', 'nc-4.access')),
    ('accounts', ('nc-2.1', 'nc-1.3', 'nc-1.4', 'nc-3.handoff', 'nc-3.6', 'nc-3.data')),
    ('billing', ('nc-2.invoice', 'nc-2.5')),
    ('rollout', ('nc-4.1', 'nc-4.2', 'nc-4.robin', 'nc-4.12')),
    ('cynet', ('nc-3.1', 'nc-3.2', 'nc-3.3', 'nc-3.agents')),
    ('assess', ('nc-4.inventory', 'nc-4.network', 'nc-4.docs')),
    ('migration', ('nc-5.1', 'nc-5.2', 'nc-5.3', 'nc-5.voip')),
    ('reports', ('nc-6.reports',)),
]


def status_complete(sid, row=None, status=None):
    '''Done, N/A (skipped), or a partial agent check (nc-4.2 / nc-3.agents only).'''
    st = status if status is not None else (row or {}).get('Status')
    if st in COMPLETE:
        return True
    return st == 'partial' and sid in PARTIAL_COMPLETE


def stage_index(sid):
    for i, (_name, ids) in enumerate(NEW_CLIENT_STAGES):
        if sid in ids:
            return i
    return None


def cynet_anytime(track, rows):
    '''True when the Cynet track runs outside the strict order: New Client onboardings that have the nc-3.agents step (older 39-step onboardings keep the old order).'''
    return track == 'new-client' and 'nc-3.agents' in (rows or {})


def earlier_section_incomplete(sid, rows, track):
    '''Step ids in earlier guide sections that are not yet complete. New Client only.'''
    if track != 'new-client':
        return []
    idx = stage_index(sid)
    if not idx:
        return []
    out = []
    for _name, ids in NEW_CLIENT_STAGES[:idx]:
        for x in ids:
            if cynet_anytime(track, rows) and x in CYNET_TRACK:
                continue   # parallel track: later sections do not wait on it
            if x == DATA_CHECK_STEP:
                continue   # NB-44: the Atera data check never blocks a later section
            r = rows.get(x)
            if r and not status_complete(x, row=r):
                out.append(x)
    return out


def _catalog_ids(cat, leg, track, rows):
    """Step ids in the track's catalog/guide display order. Use the legacy catalog when the onboarding still has old-only step ids."""
    t = ((cat or {}).get('tracks', {}).get(track) or {})
    new_ids = [s['id'] for s in t.get('steps', [])]
    old_ids = [s['id'] for s in ((leg or {}).get('tracks', {}).get(track) or {}).get('steps', [])]
    inst = set(rows or [])
    if inst & (set(old_ids) - set(new_ids)):
        return old_ids
    explicit = t.get('guide_order') or (NEW_CLIENT_GUIDE_ORDER if track == 'new-client' else [])
    if explicit:
        have = set(new_ids)
        return [x for x in explicit if x in have] + [x for x in new_ids if x not in explicit]
    return new_ids or old_ids


def ordered_step_ids(cat, leg, track, rows):
    """Instance step ids in that track's catalog order. Custom / extra steps come last, by Sort."""
    seen, out = set(), []
    for sid in _catalog_ids(cat, leg, track, rows):
        if sid in rows and sid not in seen:
            out.append(sid); seen.add(sid)
    rest = [sid for sid in rows if sid not in seen]
    rest.sort(key=lambda s: ((rows[s] or {}).get('Sort') or 0, s or ''))
    return out + rest


def cynet_push_master():
    """Global kill switch ONB_CYNET_PUSH (env file). 'off' (also 0/false/no) pauses every client's Cynet push whatever the per-client toggle says. Unset or 'on' = per-client toggles decide."""
    return (os.environ.get('ONB_CYNET_PUSH') or 'on').strip().lower() not in ('off', '0', 'false', 'no')


def cynet_push_flag(i):
    """Per-client toggle 'Grokbot pushes Cynet: On/Off' (instance note line, latest wins; the guide and `botctl cynet-push` write it). DEFAULT IS OFF for every client."""
    last = 'off'
    for m in CYNET_PUSH_RE.finditer((i or {}).get('Notes') or ''):
        last = m.group(1).lower()
    return last == 'on'


# ---------- Cynet group-name override (Allen approved Cynet-safe names, Dec 11 2026) ----------
# Cynet rejects & , and ' in group names. When Allen approves a Cynet-safe name for a client, it is stored as an instance note line
# "Cynet group name: <name> (approved by <who>)" (latest wins), the same way as the per-client push toggle. An override is honoured only
# when it is the Atera customer name with just those characters removed or '&' written as 'and' (cynet_safe_equivalent), so it can never
# point a client at another client's group. Without an override the group name is the exact Atera customer name, as before.
CYNET_GROUP_NAME_RE = re.compile(r'Cynet group name:\s*(.+?)\s*$', re.I | re.M)
CYNET_BAD_CHARS = "&,'\u2019"


def cynet_group_override(i):
    last = ''
    for m in CYNET_GROUP_NAME_RE.finditer((i or {}).get('Notes') or ''):
        last = re.sub(r'\s*\(approved by .*\)\s*$', '', m.group(1)).strip()
    return last


def _cynet_name_key(n):
    n = (n or '').replace('&', ' and ')
    n = ''.join(ch for ch in n if ch not in CYNET_BAD_CHARS)
    return ' '.join(n.lower().split())


def cynet_safe_equivalent(override, atera_name):
    o = (override or '').strip()
    return bool(o) and not any(ch in o for ch in CYNET_BAD_CHARS) and _cynet_name_key(o) == _cynet_name_key(atera_name)


def cynet_group_name(i, atera_name):
    """The Cynet group name for this onboarding: the approved override when there is a valid one, else the exact Atera customer name."""
    o = cynet_group_override(i)
    return o if o and atera_name and cynet_safe_equivalent(o, atera_name) else atera_name


def cynet_group_name_cmd(g, iid, set_name=None, approved_by=None):
    i = instance(g, iid)
    atera_name = None
    aid = atera_info(i)[0]
    if aid and str(aid).isdigit():
        import atera_write as W
        try: _, cur = W.http('GET', f'/customers/{int(aid)}'); atera_name = (cur.get('CustomerName') or '').strip() or None
        except (Exception, SystemExit): pass
    atera_name = atera_name or i.get('Title')
    if set_name is not None:
        set_name = set_name.strip()
        if not cynet_safe_equivalent(set_name, atera_name):
            raise SystemExit(f"refused: {set_name!r} is not a Cynet-safe form of the Atera customer name {atera_name!r} (only &, comma and apostrophes may be removed, and '&' may be written 'and'). Nothing was stored.")
        line = f'Cynet group name: {set_name} (approved by {approved_by or "Allen"})'
        def go():
            cur = instance(g, iid)
            g.update('instances', cur, {'Notes': ((cur.get('Notes') or '').rstrip() + '\n' + f'[{now()} {WHO}] {line}').strip(), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
        with_retry(go); event(g, iid, 'nc-3.1', line)
        i = instance(g, iid)
    o = cynet_group_override(i)
    return {'ok': True, 'instance': iid, 'atera_name': atera_name, 'override': o or None,
            'override_valid': bool(o) and cynet_safe_equivalent(o, atera_name), 'group_name': cynet_group_name(i, atera_name)}


def cynet_manual(i):
    '''True = Cynet install is MANUAL for this client: Grokbot never pushes; nc-3.3 is one checklist box per Atera machine for the team. That is the case unless the master
    switch is on AND this client's toggle is On. Group creation and the install script (nc-3.1) are unaffected.'''
    return (not cynet_push_master()) or (not cynet_push_flag(i))


def cynet_push_request(s):
    """The pending ON-DEMAND push request the guide wrote into nc-3.3's Detail.push_request ({id,status:'pending',scope:'all'|'devices',devices:[...],by,email,at}), else None.
    A person confirmed it in the guide (dialog naming the client and the exact devices). It is a one-off and never changes the client's toggle."""
    r = parse_detail_obj(s).get('push_request') if isinstance(s, dict) else None
    return r if isinstance(r, dict) and r.get('status') == 'pending' and isinstance(r.get('devices'), list) and r.get('devices') else None


def cynet_on_demand(i, s):
    """True when nc-3.3 may run for THIS request even though the client's toggle is Off: a pending request exists and the master switch is on."""
    return bool(cynet_push_master() and cynet_push_request(s))


def step_is_manual(i, s, d):
    return bool(is_manual(s, d) or ((s or {}).get('StepId') == CYNET_PUSH_STEP and cynet_manual(i) and not cynet_on_demand(i, s)))


def atera_linked(i):
    cid, st = atera_info(i)
    return st == 'ready' and str(cid or '').isdigit()


def waiting_on(cat, leg, track, d, rows, sid=None, inst=None):
    """Earlier steps in catalog / section order that are not complete (done, N/A, or a partial agent check).
    depends is informational and is not used for gating. rows: StepId -> row for the same instance.
    Missing catalog steps (not on this onboarding) are ignored. A later section waits on any incomplete
    step in an earlier section.
    Cynet track (nc-3.1, nc-3.3, nc-3.agents) is exempt: it waits only for its own earlier Cynet step and, when inst is given, for the
    Atera customer link (reported as nc-1.3). Other steps ignore the Cynet track, except nc-3.2 which still needs nc-3.1."""
    sid = sid or (d or {}).get('id')
    if not sid:
        return []
    if cynet_anytime(track, rows):
        if sid in CYNET_TRACK:
            w = [x for x in CYNET_AFTER.get(sid, ()) if rows.get(x) and not status_complete(x, row=rows.get(x))]
            if inst is not None and not atera_linked(inst) and ATERA_LINK_STEP in rows:
                w.insert(0, ATERA_LINK_STEP)
            return w
    if sid == DATA_CHECK_STEP and track == 'new-client':   # NB-44: waits only for the Atera link
        return [ATERA_LINK_STEP] if (inst is not None and not atera_linked(inst) and ATERA_LINK_STEP in rows) else []
    order = ordered_step_ids(cat, leg, track, rows)
    earlier = []
    skip = (set(CYNET_TRACK) - set(MAIN_AFTER_CYNET.get(sid, ())) if cynet_anytime(track, rows) else set()) | {DATA_CHECK_STEP}
    if sid in order:
        earlier = [x for x in order[:order.index(sid)] if x not in skip and not status_complete(x, row=rows.get(x))]
    for x in earlier_section_incomplete(sid, rows, track):
        if x not in earlier:
            earlier.append(x)
    return earlier


def next_open_step(cat, leg, track, rows):
    """First step in catalog order that is not complete (done, N/A, or a partial agent check), or None."""
    skip = (set(CYNET_TRACK) if cynet_anytime(track, rows) else set()) | {DATA_CHECK_STEP}   # the Cynet track and the Atera data check are parallel (cynet_next_steps / atera_data_*)
    for sid in ordered_step_ids(cat, leg, track, rows):
        if sid in skip:
            continue
        if not status_complete(sid, row=rows.get(sid)):
            return sid
    return None


def slim(s): return {k: s.get(k) for k in ('StepId', 'Title', 'Section', 'StepGroup', 'Tag', 'Auto', 'Status', 'BotQueue', 'ApprovalRequired', 'Approved', 'ApprovedBy', 'BotResult', 'Notes', 'UpdatedByName', 'UpdatedAtIso')}


def catalog_info(cat, leg, track):
    t = cat['tracks'].get(track)
    if not t: raise SystemExit('unknown track; choose ' + ', '.join(cat['tracks']))
    steps = []
    for s in t['steps']:
        man = is_manual({'Tag': s.get('tag')}, s)
        ck = checklist_def(s)
        steps.append({'id': s['id'], 'title': s['title'], 'owner': 'Team' if man else ('Grokbot + client' if s.get('tag') == 'BOT+CLIENT' else 'Grokbot'),
                      'manual': man, 'gate': needs_gate({}, s, man), 'hold': bool(s.get('hold')), 'auto_approved_for_policy_requesters': needs_gate({}, s, man) and not s.get('hold'),
                      'gate_label': s.get('gate_label', ''), 'auto': s.get('auto'),
                      'depends': s.get('depends', []), 'merged_from': s.get('merged_from', []),
                      'checklist': [{'id': it['id'], 'label': it['label'], 'group': it.get('group') or ''} for it in ck]})
    old = {x['id']: x.get('merged_into') for x in ((leg or {}).get('tracks', {}).get(track, {}).get('steps', []))}
    for s in t['steps']:
        for m in s.get('merged_from', []): old.setdefault(m, s['id'])
    return {'track': track, 'count': len(steps), 'steps': steps, 'legacy_map': old}


AT_PENDING, AT_REVIEW, AT_ERROR, AT_INPUT = 'pending_atera', 'needs_review', 'atera_error', 'needs_input'
AT_CHOICE = 'needs_choice'   # similar / existing Atera client or contact found and the user has not chosen yet (the guide shows the buttons)


def atera_info(i):
    """The app keeps the Atera link state in AteraCustomerId: a numeric id, or a marker while a New customer request is open."""
    a = (i.get('AteraCustomerId') or '').strip()
    if a == AT_PENDING: return None, 'pending'
    if a == AT_REVIEW: return None, 'needs_review'
    if a == AT_ERROR: return None, 'error'
    if a == AT_INPUT: return None, 'needs_input'
    if a == AT_CHOICE: return None, 'needs_choice'
    return (a or None), ('ready' if a else 'none')


def parse_request(notes):
    """Fields of the structured 'New customer request' note the app writes: Customer / Domain / Contact / Requested by / Notes."""
    m = re.search(r'\[\d{4}-\d\d-\d\dT[^\]]*\] New customer request[^\n]*\n((?:(?!\n\[\d{4}-\d\d-\d\dT).)*)', notes or '', re.S)
    f = {}
    for line in (m.group(1) if m else '').split('\n'):
        k, _, v = line.partition(': ')
        if k in ('Customer', 'Domain', 'Contact', 'Requested by', 'Notes') and k not in f: f[k] = v.strip()
    return f


def parse_contact(contact_line):
    """Name and email from a 'Name <email>' Contact line. Both are required; otherwise (None, None)."""
    m = re.match(r'^\s*(.*?)\s*<([^>]+)>\s*$', (contact_line or '').strip())
    if not m: return None, None
    name, email = m.group(1).strip(), m.group(2).strip()
    if not name or not re.match(r'^[^@\s]+@[^@\s]+\.[^@\s]+$', email, re.I): return None, None
    return name, email


def _helper(argv):
    """Run atera_write.main in-process (dry run unless '--execute' is in argv); returns (exit code, parsed JSON output)."""
    import io, contextlib
    sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent)); import atera_write as W
    buf = io.StringIO(); code = 0
    with contextlib.redirect_stdout(buf):
        try: code = W.main(argv) or 0
        except SystemExit as e: code = e.code if isinstance(e.code, int) else 1
    try: j = json.loads(buf.getvalue() or '{}')
    except ValueError: j = {'raw': buf.getvalue()[:500]}
    return code, j


def add_request_contact(iid, cid, contact_line, who, helper):
    """Add the request's main contact to the new Atera customer (dry run first, then execute). Never raises; returns {added, note}."""
    m = re.match(r'^\s*(.*?)\s*<([^>]+)>\s*$', contact_line or '')
    if not m: return {'added': False, 'note': 'No main contact e-mail was given in the request, so no contact was added.'}
    name, email = m.group(1).strip(), m.group(2).strip()
    parts = re.sub(r'^(dr|mr|mrs|ms)\.?\s+', '', name, flags=re.I).split()
    argv = ['--tool-request', iid, '--approved-by', who, 'contact-create', '--customer-id', str(cid), '--email', email, '--contact-person']
    if parts: argv += ['--firstname', parts[0]]
    if len(parts) > 1: argv += ['--lastname', ' '.join(parts[1:])]
    try:
        code, dry = helper(argv)
        if code != 0 or dry.get('problems') or not ((dry.get('checks') or {}).get('approval') or {}).get('ok'):
            probs = (dry.get('problems') or []) + (((dry.get('checks') or {}).get('approval') or {}).get('problems') or []) or ['helper refused']
            return {'added': False, 'email': email, 'note': f'The main contact {email} was NOT added: ' + '; '.join(probs)[:300] + '. Add them in Atera by hand.'}
        code, ex = helper(['--execute'] + argv)
        if code != 0:
            return {'added': False, 'email': email, 'note': f'The main contact {email} was NOT added: ' + '; '.join(ex.get('problems') or ['Atera refused'])[:300] + '. Add them in Atera by hand.'}
        return {'added': True, 'email': email, 'note': f'Main contact added as the contact person: {name} <{email}>.'}
    except Exception as e:
        return {'added': False, 'email': email, 'note': f'The main contact {email} was NOT added ({str(e)[:150]}). Add them in Atera by hand.'}


def _nm():
    sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent)); import namematch as N; return N


def live_customers(W):
    """Every Atera customer as {'id','name','domain'} (read-only GETs)."""
    return [{'id': c['CustomerID'], 'name': (c.get('CustomerName') or '').strip(), 'domain': (c.get('Domain') or '').strip().lower()} for c in W.get_paged('/customers')]


def live_contacts(W):
    """Every non-archived Atera contact as {'id','cust','name','email'} (read-only GETs)."""
    out = []
    for c in W.get_paged('/contacts'):
        if c.get('Archived'): continue
        out.append({'id': c.get('EndUserID'), 'cust': c.get('CustomerID'), 'name': ' '.join(x for x in ((c.get('Firstname') or '').strip(), (c.get('Lastname') or '').strip()) if x),
                    'email': (c.get('Email') or '').strip().lower()})
    return out


def candidates_note(kind, dec, extra=None):
    """One JSON line the guide reads to show the buttons: Match candidates: {...}. Names, ids and domains only."""
    c = [{k: m.get(k) for k in ('id', 'cust', 'name', 'email', 'domain', 'score', 'why', 'strong')} for m in (dec.get('candidates') or [])]
    return 'Match candidates: ' + json.dumps(dict({'kind': kind, 'allow_new': bool(dec.get('allow_new', True)), 'why': dec.get('why'), 'candidates': c}, **(extra or {})), separators=(',', ':'))



def decide_request(W, i, req, cname, cemail, cache):
    """Pure-ish: what to do with one pending request, from LIVE Atera. cache holds the customers / contacts fetched once per run.
    -> {'customer': decide_customer(...), 'contact': decide_contact(...) or None, 'matches': [...]}"""
    N = _nm(); notes = i.get('Notes') or ''
    name, domain = (i.get('Title') or '').strip(), (req.get('Domain') or '').strip().lower()
    if 'customers' not in cache: cache['customers'] = live_customers(W)
    matches = N.rank_customers(name, domain, cache['customers'], cemail)
    c_choice, k_choice = N.parse_choice(notes, 'Customer'), N.parse_choice(notes, 'Contact')
    cd = N.decide_customer(c_choice, matches)
    if cd['action'] == 'link' and not any(str(c['id']) == cd['id'] for c in cache['customers']):
        return {'customer': {'action': 'missing', 'id': cd['id'], 'why': f'the existing client you chose (#{cd["id"]}) is no longer in Atera'}, 'contact': None, 'matches': matches}
    ct = None
    if cd['action'] == 'link':
        if 'contacts' not in cache: cache['contacts'] = live_contacts(W)
        ct = N.decide_contact(k_choice, cemail, N.rank_contacts(cname, cemail, cache['contacts'], cd['id']), cd['id'])
    elif cd['action'] == 'create' and k_choice and k_choice[0] == 'existing':
        ct = {'action': 'skip', 'id': k_choice[1], 'why': 'chosen in the form'}
    return {'customer': cd, 'contact': ct, 'matches': matches}


def process_customer_requests(g, dry_run=False, max_creates=5):
    sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent)); import atera_write as W
    results, creates, cache = [], 0, {}
    for i in g.items('instances'):
        if (i.get('AteraCustomerId') or '').strip() != AT_PENDING: continue
        iid, name = i['OnbInstanceId'], (i.get('Title') or '').strip()
        r = {'instance': iid, 'name': name}; results.append(r)
        if i.get('Archived'): r['outcome'] = 'skipped: archived'; continue
        req = parse_request(i.get('Notes')); domain = (req.get('Domain') or '').strip().lower()
        who = (i.get('_created_by_email') or '').strip() or (req.get('Requested by') or '').strip()   # SharePoint's own record first
        r.update(domain=domain or None, approved_by=who)

        def finish(status, note, outcome):
            r['outcome'] = outcome
            if dry_run: return
            def go():
                cur = instance(g, iid); g.update('instances', cur, {'AteraCustomerId': status, 'UpdatedByName': WHO, 'UpdatedAtIso': now(),
                    'Notes': ((cur.get('Notes') or '') + '\n' + f'[{now()} {WHO}] {note}').strip()})
            with_retry(go); event(g, iid, '', f'Atera request: {outcome}')
        if not name or not re.match(r'^[^@\s]+@[^@\s]+\.[^@\s]+$', who):
            finish(AT_REVIEW, 'Atera request not processed: the request has no customer name or no valid submitter e-mail. Nothing was created.', 'needs_review: incomplete request'); continue
        cname, cemail = parse_contact(req.get('Contact'))
        if not cname or not cemail:
            finish(AT_INPUT, 'Main contact name and email are required', 'needs_input: contact required'); continue
        try: dec = decide_request(W, i, req, cname, cemail, cache)
        except (Exception, SystemExit) as e:
            r['outcome'] = 'deferred: could not read Atera (' + str(e)[:120] + ')'; continue   # stay pending, retry next round. Nothing created.
        cd, ct = dec['customer'], dec['contact']
        r['decision'] = {'customer': cd['action'], 'contact': (ct or {}).get('action'), 'why': cd.get('why')}
        if cd['action'] == 'missing':
            finish(AT_CHOICE, cd['why'] + '. Nothing was created. Choose again below.\n' + candidates_note('customer', {'candidates': dec['matches'], 'allow_new': True, 'why': cd['why']}), 'needs_choice: chosen client missing'); continue
        if cd['action'] == 'ask':
            lst = '; '.join(f"#{m['id']} {m['name']} ({m['score']}%, {m['why']})" for m in cd['candidates'])
            finish(AT_CHOICE, f"{cd['why'][0].upper() + cd['why'][1:]}. Nothing was created or changed. Similar Atera clients: {lst}. Choose in the guide: use an existing client" + (' or create a new one.' if cd.get('allow_new') else '.') + '\n' + candidates_note('customer', cd),
                   'needs_choice: similar or existing client'); r['candidates'] = cd['candidates']; continue
        if cd['action'] == 'link':
            cid = int(cd['id'])
            if ct and ct['action'] == 'ask':
                finish(AT_CHOICE, f"Client #{cid} is linked as the existing client, but {ct['why']}. Nothing was created. Choose below: use that contact or create a new one.\n" + candidates_note('contact', ct, {'customer_id': cid}), 'needs_choice: similar contact'); continue
            if dry_run: r['outcome'] = f'would link existing Atera #{cid}, no customer created (dry run)'; r['contact_decision'] = ct; continue
            contact = {'added': False, 'note': ''}
            if ct and ct['action'] == 'create':
                contact = add_request_contact(iid, cid, req.get('Contact'), who, _helper)
            elif ct: contact['note'] = f'Main contact not created: {ct["why"]}' + (f' (existing Atera contact #{ct["id"]})' if ct.get('id') else '') + '.'
            r['atera_customer_id'] = cid; r['contact'] = contact
            nm = next((c['name'] for c in cache['customers'] if str(c['id']) == str(cid)), '')
            finish(str(cid), f'Existing Atera customer #{cid} {nm} linked ({cd["why"]}). No Atera customer was created. ' + contact['note'], f'linked existing Atera #{cid}' + (' + contact' if contact.get('added') else ''))
            continue
        # action == create: the exact dry run first (its own duplicate guard still runs and is never relaxed)
        argv = ['--tool-request', iid, '--approved-by', who, 'customer-create', '--name', name] + (['--domain', domain] if domain else [])
        code, dry = _helper(argv)
        dups = ((dry.get('checks') or {}).get('duplicate_customer') or {}).get('matches') or []
        if dups:
            m = [{'id': d.get('CustomerID'), 'name': d.get('CustomerName'), 'domain': d.get('Domain'), 'score': 100, 'why': ', '.join(d.get('match') or []), 'strong': True} for d in dups]
            r['duplicates'] = dups
            finish(AT_CHOICE, 'Atera already has a client with this name or domain, so nothing was created. Choose the existing client below.\n' + candidates_note('customer', {'candidates': m, 'allow_new': False, 'why': 'exact match in Atera'}), 'needs_choice: duplicate'); continue
        appr = (dry.get('checks') or {}).get('approval') or {}
        if code != 0 or not appr.get('ok') or dry.get('problems'):
            probs = (dry.get('problems') or []) + (appr.get('problems') or []) or [str(dry.get('raw') or 'helper failed')]
            finish(AT_ERROR, 'Atera customer not created: ' + '; '.join(probs)[:400], 'error: ' + '; '.join(probs)[:200]); continue
        if dry_run: r['outcome'] = 'would create in Atera (dry run, nothing sent)'; r['request'] = dry.get('request'); continue
        if creates >= max_creates: r['outcome'] = 'deferred: max creates per run reached'; continue
        creates += 1
        code, ex = _helper(['--execute'] + argv)
        new = ex.get('new_customer') or []
        if code != 0:
            probs = ex.get('problems') or ['helper refused']
            dup2 = ((ex.get('checks') or {}).get('duplicate_customer') or {}).get('matches') or []
            finish(AT_CHOICE if dup2 else AT_ERROR, 'Atera customer not created: ' + '; '.join(probs)[:400], 'needs_choice: duplicate' if dup2 else 'error: ' + '; '.join(probs)[:200]); continue
        if len(new) != 1:
            finish(AT_REVIEW, f'The Atera create call was accepted but the new customer could not be confirmed ({len(new)} matches by name). Check Atera before doing anything else. Nothing else was changed.', 'needs_review: could not confirm id'); continue
        cid = new[0]['CustomerID']
        try: _, cur = W.http('GET', f'/customers/{cid}')   # verify with a GET
        except Exception as e: cur = {'err': str(e)[:100]}
        if W.norm(cur.get('CustomerName')) != W.norm(name):
            finish(AT_REVIEW, f'Created Atera customer #{cid} but the check read back a different name. Check Atera. Nothing else was changed.', 'needs_review: verify failed'); continue
        r['atera_customer_id'] = cid
        if ct and ct['action'] == 'skip': contact = {'added': False, 'note': f'Main contact not created: {ct["why"]}' + (f' (existing Atera contact #{ct["id"]})' if ct.get('id') else '') + '.'}
        else: contact = add_request_contact(iid, cid, req.get('Contact'), who, _helper)
        r['contact'] = contact
        finish(str(cid), f'Atera customer created and verified: #{cid} {cur.get("CustomerName")}' + (f' (domain {cur.get("Domain")})' if cur.get('Domain') else '')
               + f'. Approved by {who} (submitted in the onboarding tool). ' + contact['note'] + ' No address, ZIP or phone was entered.', f'created Atera #{cid}' + (' + contact' if contact.get('added') else ''))
    return {'ok': True, 'dry_run': dry_run, 'pending': len(results), 'results': results}



AUTO_RUN_RE = re.compile(r'Auto-run Grokbot steps:\s*(on|off)\b', re.I)

def auto_run_enabled(i):
    """Per-instance Auto-run Grokbot steps toggle, stored in Notes. Default ON (missing means on). The latest on/off line wins."""
    last = None
    for m in AUTO_RUN_RE.finditer(i.get('Notes') or ''):
        last = m.group(1).lower()
    return last != 'off'


def write_auto_run(notes, on=True, who=None, ts=None):
    """Append an Auto-run on/off line (latest wins). Does not rewrite the rest of Notes."""
    stamp = f'[{ts or now()} {who or WHO}] '
    line = stamp + f'Auto-run Grokbot steps: {"on" if on else "off"}'
    raw = (notes or '').rstrip()
    return (raw + ('\n' if raw else '') + line).strip()


def _enqueue(g, i, s, sid, who, dry_run, queued, held):
    """Queue one ready Grokbot step, or set needs_input if held / uncovered and not yet Approved.
    Once Approved is ticked in the app, auto-queue starts the step; a person does not re-queue it."""
    d = detail(catalog(), i.get('Track'), s, legacy_catalog())
    man = is_manual(s, d) if not s.get('IsCustom') else s.get('Tag') not in BOT_TAGS
    s2 = dict(s)
    if who and not (s2.get('ApprovedBy') or '').strip():
        s2['ApprovedBy'] = who
    gi = gate_info(g, i, s2, d, man, catalog())
    rec = {'instance': i['OnbInstanceId'], 'name': i.get('Title'), 'step': sid, 'title': s.get('Title'), 'requester': who or None}
    needs_tick = (gi['hold'] or gi['gate']) and not s.get('Approved')
    if needs_tick:
        why = ('it is a held step (purchase / report recipients / contact creation)' if gi['hold']
               else f"the requester ({who or 'unknown'}) is not covered by the auto-approval policy")
        rec.update(outcome='needs_input', reason=why)
        held.append(rec)
        if dry_run:
            return
        def go(iid=i['OnbInstanceId'], sid=sid, who=who, why=why):
            cur = step(g, iid, sid)
            note = f'Auto-run did not queue this step: {why}. Approve it in the app; auto-queue will start it once it is approved or marked N/A.'
            g.update('steps', cur, {'Status': 'needs_input', 'StatusBy': WHO, 'StatusAtIso': now(), 'BotQueue': '',
                'ApprovedBy': who or cur.get('ApprovedBy') or '', 'BotResult': 'approve: ' + why,
                'UpdatedByName': WHO, 'UpdatedAtIso': now(),
                'Notes': ((cur.get('Notes') or '') + '\n' + f'[{now()} {WHO}] {note}').strip()})
        with_retry(go)
        event(g, i['OnbInstanceId'], sid, 'auto-run: needs input — ' + why[:180])
    else:
        rec['outcome'] = 'queued'
        queued.append(rec)
        if dry_run:
            return
        def go(iid=i['OnbInstanceId'], sid=sid, who=who):
            cur = step(g, iid, sid)
            note = f'Auto-queued for Grokbot. Requester: {who or "(none)"} (instance creator).'
            f = {'BotQueue': 'queued', 'ApprovedBy': who or cur.get('ApprovedBy') or '',
                'UpdatedByName': WHO, 'UpdatedAtIso': now(),
                'Notes': ((cur.get('Notes') or '') + '\n' + f'[{now()} {WHO}] {note}').strip()}
            if (cur.get('Status') or '') == 'needs_input':
                f.update(Status='todo', StatusBy=WHO, StatusAtIso=now())
            g.update('steps', cur, f)
        with_retry(go)
        event(g, i['OnbInstanceId'], sid, f'auto-queued (requester {who})')


def _maybe_queue_bot_step(g, cat, leg, i, s, sid, who, dry_run, queued, held):
    d = detail(cat, i.get('Track'), s, leg)
    man = is_manual(s, d) if not s.get('IsCustom') else s.get('Tag') not in BOT_TAGS
    if man or (sid == CYNET_PUSH_STEP and cynet_manual(i)):   # manual Cynet install: Grokbot never pushes
        return
    tag = s.get('Tag')
    if not s.get('IsCustom') and d.get('lock_tag') and d.get('tag'):
        tag = d.get('tag')
    if tag not in BOT_TAGS:
        return
    st = (s.get('Status') or 'todo').strip()
    bq = (s.get('BotQueue') or '').strip()
    # Held/gated steps left in needs_input become queueable once Approved is ticked in the app.
    if st == 'needs_input' and s.get('Approved'):
        st = 'todo'
    if st != 'todo':
        return
    if bq in ('queued', 'running', 'completed', 'failed', 'paused'):
        return
    _enqueue(g, i, s, sid, who, dry_run, queued, held)


# ---------- Guide presence (heartbeat / Refresh; stored in instance Notes, no new SharePoint column) ----------
# One replaceable line: "Guide presence: viewed=ISO refresh=ISO". The app writes viewed ~every 60s while a
# signed-in user has the onboarding open in a visible tab, and sets refresh=now when they click Refresh.
PRESENCE_RE = re.compile(r'^Guide presence:\s*viewed=(\S+)(?:\s+refresh=(\S+))?\s*$', re.M | re.I)
AGENT_VIEW_WINDOW = datetime.timedelta(minutes=3)
AGENT_CHECK_THROTTLE = datetime.timedelta(minutes=2)
OPEN_AGENT_STATUSES = ('todo', 'in_progress', 'partial')


def now_dt():
    return datetime.datetime.now(datetime.timezone.utc)


def parse_iso_dt(s):
    return _parse_seen(s)


def presence_of(notes):
    """Latest Guide presence line: viewed/refresh as datetimes plus the raw ISO strings."""
    viewed = refresh = viewed_raw = refresh_raw = None
    for m in PRESENCE_RE.finditer(notes or ''):
        viewed_raw = m.group(1)
        refresh_raw = m.group(2) if m.lastindex and m.group(2) else None
        if (refresh_raw or '').lower() in ('', 'none', '-'):
            refresh_raw = None
        viewed, refresh = parse_iso_dt(viewed_raw), parse_iso_dt(refresh_raw)
    return {'viewed': viewed, 'refresh': refresh, 'viewed_raw': viewed_raw, 'refresh_raw': refresh_raw}


def write_presence(notes, viewed=None, refresh=None, keep_refresh=True):
    """Replace (or add) the Guide presence line. Does not append a growing note.
    Pass refresh='' to clear it; omit refresh (keep_refresh=True) to leave a pending Refresh in place."""
    cur = presence_of(notes)
    v = viewed or cur.get('viewed_raw') or ''
    if refresh is None and keep_refresh:
        r = cur.get('refresh_raw') or ''
    else:
        r = refresh or ''
    if not v:
        return notes or ''
    line = f'Guide presence: viewed={v}' + (f' refresh={r}' if r else '')
    raw = notes or ''
    if PRESENCE_RE.search(raw):
        return PRESENCE_RE.sub(line, raw)
    return (raw.rstrip() + ('\n' if raw.strip() else '') + line).strip()


def step_checked_at(s):
    raw = (parse_detail_obj(s) or {}).get('checked_at')
    return parse_iso_dt(raw), raw


def latest_agent_checked_at(rows):
    best, raw = None, None
    for sid in PARTIAL_OK_STEPS:
        s = (rows or {}).get(sid)
        if not s:
            continue
        dt, r = step_checked_at(s)
        if dt and (best is None or dt > best):
            best, raw = dt, r
    return best, raw


def open_agent_steps(rows):
    out = []
    for sid in PARTIAL_OK_STEPS:
        s = (rows or {}).get(sid)
        if not s:
            continue
        st = (s.get('Status') or 'todo').strip()
        if st in OPEN_AGENT_STATUSES:
            out.append(sid)
    return out


def presence_due(i, last_dt=None, now=None):
    """Whether a view-gated check should run: guide open in the last ~3 minutes, or Refresh newer than last_dt."""
    now = now or now_dt()
    if i.get('Archived'):
        return False, 'archived'
    pres = presence_of(i.get('Notes'))
    refresh, viewed = pres.get('refresh'), pres.get('viewed')
    if refresh and (last_dt is None or refresh > last_dt):
        return True, 'refresh'
    if viewed and (now - viewed) <= AGENT_VIEW_WINDOW:
        if last_dt and (now - last_dt) < AGENT_CHECK_THROTTLE:
            return False, 'throttled'
        return True, 'viewed'
    return False, 'not_viewed'


def agent_check_reason(i, rows, now=None):
    """Why (or why not) this onboarding should be agent-checked right now. (should_check, reason)."""
    if i.get('Archived'):
        return False, 'archived'
    if not open_agent_steps(rows):
        return False, 'no_open_agent_steps'
    last_dt, _ = latest_agent_checked_at(rows)
    return presence_due(i, last_dt, now=now)


def handoff_check_reason(i, rows, now=None):
    """Why (or why not) to poll nc-3.handoff (IT Information Document) right now."""
    if i.get('Archived'):
        return False, 'archived'
    s = (rows or {}).get('nc-3.handoff')
    if not s:
        return False, 'no_handoff_step'
    st = (s.get('Status') or 'todo').strip()
    if st not in ('todo', 'in_progress'):
        return False, 'handoff_not_open'
    if (s.get('BotQueue') or '').strip() in ('queued', 'running'):
        return False, 'already_queued'
    raw = (parse_detail_obj(s) or {}).get('checked_at') or s.get('UpdatedAtIso')
    return presence_due(i, parse_iso_dt(raw), now=now)


# ---------- Company / brand (Alpha CIS or Best Fit IT) ----------
# Stored on the instance as a note line 'Company / brand: <name>' (latest wins, default Alpha CIS): no SharePoint schema change needed.
BRAND_RE = re.compile(r'^[ \t]*(?:\[\d{4}-\d{2}-\d{2}T[^\]\n]*Z [^\]\n]*\][ \t]*)?Company / brand:[ \t]*(Alpha CIS|Best Fit IT)[ \t]*\r?$', re.I | re.M)   # whole selector line only
BRAND_NA_STEPS = {'Best Fit IT': ('nc-2.1', 'nc-2.invoice', 'nc-2.5')}   # QuickBooks customer, first invoice, recurring invoicing
BRAND_NA_MARK = '[auto] Best Fit IT'


def brand_of(i):
    last = 'Alpha CIS'
    for m in BRAND_RE.finditer((i or {}).get('Notes') or ''):
        last = 'Best Fit IT' if m.group(1).lower() == 'best fit it' else 'Alpha CIS'
    return last


def brand_na_apply(g, i, rows, dry_run=False):
    """Best Fit IT clients are not billed through Alpha CIS QuickBooks: mark the QuickBooks / billing steps N/A, once.
    A step that is already done or N/A is left alone, and a step someone reopens afterwards is not N/A'd again (the mark stays in its notes)."""
    out = []
    for sid in BRAND_NA_STEPS.get(brand_of(i), ()):
        s = rows.get(sid)
        if not s or (s.get('Status') or 'todo') in COMPLETE or BRAND_NA_MARK in (s.get('Notes') or ''): continue
        out.append({'instance': i['OnbInstanceId'], 'step': sid, 'outcome': 'N/A (Best Fit IT: QuickBooks and billing are not used)'})
        if dry_run: continue
        def go(iid=i['OnbInstanceId'], sid=sid):
            cur = step(g, iid, sid)
            g.update('steps', cur, {'Status': 'skipped', 'StatusBy': WHO, 'StatusAtIso': now(), 'BotQueue': '', 'UpdatedByName': WHO, 'UpdatedAtIso': now(),
                'BotResult': 'N/A: Best Fit IT clients are not billed through Alpha CIS QuickBooks.',
                'Notes': ((cur.get('Notes') or '') + '\n' + f'[{now()} {WHO}] {BRAND_NA_MARK} client: QuickBooks and billing steps are N/A (not billed through Alpha CIS QuickBooks).').strip()})
            return cur
        with_retry(go); s['Status'] = 'skipped'; s['Notes'] = (s.get('Notes') or '') + BRAND_NA_MARK
        event(g, i['OnbInstanceId'], sid, 'status → skipped (Best Fit IT: no QuickBooks / billing)')
    return out


# ---------- Atera onboarding ticket (see atera_ticket.py) ----------
_TICKET_AT = {}


def _ticket_mod():
    sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent)); import atera_ticket as T; return T


def ticket_client(dry_run=False, request=None):
    T = _ticket_mod()
    if request is not None: return T.Atera(request=request, dry_run=dry_run, audit=False)
    if dry_run: return T.Atera(dry_run=True)
    if 'live' not in _TICKET_AT: _TICKET_AT['live'] = T.Atera()   # kept for the watcher loop: its contacts cache is reused
    return _TICKET_AT['live']


def ticket_eligible(i, T=None):
    """New-client onboardings that are not archived, not skipped, and whose Atera customer id is a real number."""
    T = T or _ticket_mod()
    cid, st = atera_info(i)
    if i.get('Archived'): return False, 'archived'
    if i.get('Track') != 'new-client': return False, 'not a new-client onboarding'
    if i.get('OnbInstanceId') in T.skip_ids(): return False, 'skipped (ONB_TICKET_SKIP)'
    if st != 'ready' or not str(cid).isdigit(): return False, 'no Atera customer yet'
    return True, ''


def ticket_rows(cat, leg, i, rows):
    """Ordered step dicts for atera_ticket.sync_instance (guide order, same as the numbering shown in the guide)."""
    out = []
    for sid in ordered_step_ids(cat, leg, i.get('Track'), rows):
        s = rows[sid]; d = detail(cat, i.get('Track'), s, leg)
        man = (s.get('Tag') not in BOT_TAGS) if s.get('IsCustom') else is_manual(s, d)
        out.append({'sid': sid, 'title': (s.get('Title') or d.get('title') or sid), 'code': _ticket_mod().code_of(s.get('Status')),
                    'who': (s.get('StatusBy') or s.get('UpdatedByName') or WHO), 'result': s.get('BotResult') or '', 'owner': 'Team' if man else 'Grokbot'})
    return out


def ticket_sync_all(g, iid=None, dry_run=False, insts=None, allrows=None, request=None):
    """Create / update / resolve the Atera onboarding ticket of every eligible onboarding (or just iid). Never raises."""
    T = _ticket_mod(); out = []
    if not T.enabled(): return {'ok': True, 'enabled': False, 'results': []}
    try:
        cat, leg = catalog(), legacy_catalog()
        insts = insts if insts is not None else {x['OnbInstanceId']: x for x in g.items('instances')}
        if iid and iid not in insts:   # removed from the tool (or never existed): nothing to sync, not an error. Any Atera ticket is left as it is.
            return {'ok': True, 'dry_run': dry_run, 'results': [{'instance': iid, 'action': 'skipped', 'reason': 'instance not in the tool (removed); ticket left as is'}]}
        if allrows is None:
            allrows = {}
            for r in g.items('steps'): allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
            allrows = drop_cynet_rows(g, allrows)
        at = ticket_client(dry_run=dry_run, request=request)
        for k, i in insts.items():
            if iid and k != iid: continue
            ok, why = ticket_eligible(i, T)
            if not ok:
                if iid: out.append({'instance': k, 'name': i.get('Title'), 'action': 'skipped', 'reason': why})
                continue
            rows = allrows.get(k, {})
            if not rows:
                if iid: out.append({'instance': k, 'name': i.get('Title'), 'action': 'skipped', 'reason': 'no steps yet'})
                continue
            def save(st, k=k):
                def go():
                    cur = instance(g, k)
                    g.update('instances', cur, {'Notes': T.write_state(cur.get('Notes'), st, now(), WHO), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
                with_retry(go)
            inst = {'iid': k, 'name': (i.get('Title') or '').strip(), 'cid': int(atera_info(i)[0]), 'notes': i.get('Notes') or '',
                    'brand': T.brand_of(i.get('Notes')), 'created': i.get('CreatedAtIso')}
            r = T.sync_instance(at, inst, ticket_rows(cat, leg, i, rows), save)
            if r.get('action') in ('created_ticket', 'synced') and not dry_run:
                event(g, k, '', f"atera ticket #{r.get('ticket_id')}: " + ('opened' if r['action'] == 'created_ticket' else f"{r.get('comments', 0)} update(s)" + (', resolved' if r.get('resolved') else '')))
            if r.get('action') != 'no_change' or iid or r.get('adopted_existing_ticket'): out.append(r)
    except (Exception, SystemExit) as e:
        out.append({'action': 'error', 'reason': str(e)[:300]})
    return {'ok': not any(r.get('action') == 'error' for r in out), 'dry_run': dry_run, 'results': out}


def _unqueue_view_gated_polls(g, i, rows, dry_run=False):
    """Clear leftover queued waiting-check polls so the Grok runner does not pick them up.
    Leaves nc-3.handoff queued when BotResult shows the document was already found (work for the runner)."""
    released = []
    for sid in VIEW_GATED_STEPS:
        s = (rows or {}).get(sid)
        if not s or (s.get('BotQueue') or '').strip() != 'queued':
            continue
        if (s.get('Status') or '').strip() == 'in_progress':
            continue
        if sid == 'nc-3.handoff' and (s.get('BotResult') or '').lower().startswith('found'):
            continue
        rec = {'instance': i['OnbInstanceId'], 'step': sid, 'outcome': 'unqueued: view-gated'}
        released.append(rec)
        if dry_run:
            continue
        def go(iid=i['OnbInstanceId'], sid=sid):
            cur = step(g, iid, sid)
            if (cur.get('BotQueue') or '').strip() != 'queued':
                return
            g.update('steps', cur, {'BotQueue': '', 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
        with_retry(go)
        s['BotQueue'] = ''
    return released


def backfill_auto_run(g, dry_run=False):
    """Turn Auto-run on for every active (non-archived) onboarding that currently has it off. Missing already counts as on."""
    updated, skipped = [], []
    for i in g.items('instances'):
        rec = {'instance': i.get('OnbInstanceId'), 'name': i.get('Title')}
        if i.get('Archived'):
            rec['outcome'] = 'skipped: archived'
            skipped.append(rec)
            continue
        if auto_run_enabled(i):
            rec['outcome'] = 'already_on'
            skipped.append(rec)
            continue
        rec['outcome'] = 'would_enable' if dry_run else 'enabled'
        updated.append(rec)
        if dry_run:
            continue
        def go(iid=i['OnbInstanceId']):
            cur = instance(g, iid)
            g.update('instances', cur, {'Notes': write_auto_run(cur.get('Notes'), True), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
        with_retry(go)
    return {'ok': True, 'dry_run': dry_run, 'updated': updated, 'skipped': skipped}


# ---------- Cynet track (runs anytime, parallel to the guide order) ----------
_ATERA_COUNT_CACHE = {}
ATERA_COUNT_TTL = datetime.timedelta(minutes=5)


ATERA_AGENT_CACHE_FILE = pathlib.Path(os.environ.get('ONB_ATERA_AGENT_CACHE') or '/workspace/onboarding/state/atera-agents-cache.json')
ATERA_FILE_TTL = datetime.timedelta(minutes=10)


def _agent_cache_load():
    try: return json.loads(ATERA_AGENT_CACHE_FILE.read_text())
    except Exception: return {}


def _agent_cache_save(data):
    try:
        ATERA_AGENT_CACHE_FILE.parent.mkdir(parents=True, exist_ok=True)
        tmp = ATERA_AGENT_CACHE_FILE.with_suffix('.tmp'); tmp.write_text(json.dumps(data)); tmp.replace(ATERA_AGENT_CACHE_FILE)
    except Exception:
        pass


def atera_agents_cached(cid, fresh=False):
    """(count, machine names) Atera currently shows under this customer id. Read-only (the agents endpoint only; no contacts). Cached 5 minutes in-process and 10 minutes
    in a state file shared by the watcher rounds, so a per-minute pass does not hit Atera for every client. (None, []) if Atera could not be read."""
    key = str(cid); hit = _ATERA_COUNT_CACHE.get(key)
    if hit and not fresh and now_dt() - hit[0] < ATERA_COUNT_TTL:
        return hit[1], hit[2]
    if not fresh:
        fc = _agent_cache_load().get(key)
        t = parse_iso_dt((fc or {}).get('at'))
        if fc and t and now_dt() - t < ATERA_FILE_TTL:
            _ATERA_COUNT_CACHE[key] = (t, fc['n'], fc['names']); return fc['n'], fc['names']
    try:
        a = atera()
        if hasattr(a, 'paged'):
            rows = slim_atera_agents({'agents': a.paged(f'/agents/customer/{key}')}); n = len(rows)
        else:
            info = a.cmd_customer(key); rows = slim_atera_agents(info)
            n = int(info.get('agent_count') if info.get('agent_count') is not None else len(rows))
        names = [r['machine'] for r in rows]
    except Exception:
        return None, []
    _ATERA_COUNT_CACHE[key] = (now_dt(), n, names)
    data = _agent_cache_load(); data[key] = {'at': now(), 'n': n, 'names': names}; _agent_cache_save(data)
    return n, names


def atera_agent_count(cid, fresh=False):
    return atera_agents_cached(cid, fresh)[0]


def cynet_next_step(i, rows):
    """The single next Cynet-track step auto-queue may queue for this onboarding: (step_id, why_not).
    why_not is '' when it is ready to queue (still subject to status / queue / approval checks in _maybe_queue_bot_step).
    Needs only the Atera customer link; nc-3.3 (push) also needs nc-3.1 complete and at least one agent under that Atera customer id.
    nc-3.agents is a watcher-only check and is never queued here."""
    if not cynet_anytime(i.get('Track'), rows):
        return None, ''
    for sid in CYNET_QUEUEABLE:
        r = rows.get(sid)
        if not r or status_complete(sid, row=r):
            continue
        if not atera_linked(i):
            return sid, 'waiting for the Atera customer link'
        if sid == 'nc-3.3':
            if cynet_manual(i):
                return sid, 'manual install for this client: Grokbot does not deploy (team ticks each machine)'
            if rows.get('nc-3.1') and not status_complete('nc-3.1', row=rows.get('nc-3.1')):
                return sid, 'waiting for nc-3.1 (group, token, install script)'
            n = atera_agent_count(atera_info(i)[0])
            if n is None:
                return sid, 'could not read Atera agents'
            if n < 1:
                return sid, 'waiting: Atera shows 0 agents for this customer'
        return sid, ''
    return None, ''


def auto_queue_steps(g, dry_run=False):
    """Set BotQueue=queued on the single next Grokbot step (or needs_input if held / uncovered).
    The next section is never queued until every step in the current section is done, N/A, or a
    partial agent check (nc-4.2 / nc-3.agents only). Waiting checks (nc-4.2, nc-3.agents,
    nc-3.handoff) are never queued here; the customer watcher runs them only while someone has
    the guide open (or after Refresh). Never queues manual/email steps, later steps, or
    failed/needs_input/paused."""
    cat, leg = catalog(), legacy_catalog()
    insts = {i['OnbInstanceId']: i for i in g.items('instances')}
    allrows = {}
    for r in g.items('steps'):
        allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
    allrows = drop_cynet_rows(g, allrows)
    queued, held, skipped, brand_all, manual_sync = [], [], [], [], []
    try: cs = publish_cynet_settings(g, dry_run=dry_run)
    except (Exception, SystemExit) as e: cs = {'error': str(e)[:120]}
    for iid, i in insts.items():
        if i.get('Archived'):
            continue
        if not auto_run_enabled(i):
            released = _unqueue_view_gated_polls(g, i, allrows.get(iid, {}), dry_run)
            skipped.append({'instance': iid, 'outcome': 'skipped: auto-run off'})
            skipped.extend(released)
            continue
        rows = allrows.get(iid, {})
        who = requester(i, None)
        brand_na = brand_na_apply(g, i, rows, dry_run)   # Best Fit IT: QuickBooks / billing steps become N/A before anything is queued
        brand_all += brand_na
        sid = next_open_step(cat, leg, i.get('Track'), rows)
        # Section gate: do not queue a step in a later section while any earlier-section step is incomplete.
        # (next_open_step already walks guide order; this is an explicit check in case order and stages drift.)
        released = _unqueue_view_gated_polls(g, i, rows, dry_run)
        if released:
            skipped.extend(released)
        if sid and sid in VIEW_GATED_STEPS:
            skipped.append({'instance': iid, 'step': sid, 'outcome': 'skipped: view-gated waiting check'})
            continue
        if sid and not earlier_section_incomplete(sid, rows, i.get('Track')):
            if sid in MAIN_AFTER_CYNET and waiting_on(cat, leg, i.get('Track'), None, rows, sid, inst=i):
                skipped.append({'instance': iid, 'step': sid, 'outcome': 'skipped: waiting for the Cynet group (nc-3.1)'})
            else:
                _maybe_queue_bot_step(g, cat, leg, i, rows[sid], sid, who, dry_run, queued, held)
        try: cynet_publish_script_flag(g, iid=iid, dry_run=dry_run)
        except (Exception, SystemExit) as e: skipped.append({'instance': iid, 'step': CYNET_PUSH_STEP, 'outcome': 'script-flag error: ' + str(e)[:100]})
        # Cynet track: runs anytime, in parallel with the main track (its own single next step).
        if cynet_manual(i):
            try:
                ms = cynet_manual_sync(g, iid=iid, dry_run=dry_run)
                manual_sync.extend(ms['manual_clients'])
            except (Exception, SystemExit) as e:
                manual_sync.append({'instance': iid, 'outcome': 'error: ' + str(e)[:160]})
        csid, why = cynet_next_step(i, rows)
        if why:
            skipped.append({'instance': iid, 'step': csid, 'outcome': 'cynet track: ' + why})
        if csid and not why:
            _maybe_queue_bot_step(g, cat, leg, i, rows[csid], csid, who, dry_run, queued, held)
    ad = {}
    try: ad['synced'] = atera_data_sync(g, dry_run=dry_run, fetch=False)
    except (Exception, SystemExit) as e: ad['sync_error'] = str(e)[:120]
    try: ad['queued'] = atera_data_auto_queue(g, dry_run=dry_run)
    except (Exception, SystemExit) as e: ad['queue_error'] = str(e)[:120]
    res = {'ok': True, 'dry_run': dry_run, 'queued': queued, 'needs_input': held, 'skipped_instances': skipped, 'atera_data': ad}
    if brand_all: res['brand_na'] = brand_all
    if manual_sync: res['cynet_manual_sync'] = manual_sync
    res['cynet_push'] = dict(cs, per_client_default='off', clients_on=[iid for iid, x in insts.items() if not x.get('Archived') and cynet_push_flag(x)])
    ts = ticket_sync_all(g, dry_run=dry_run, insts=insts, allrows=allrows)   # Atera onboarding ticket: never breaks queueing
    if ts.get('results'): res['ticket_sync'] = ts['results']
    return res


def apply_agent_status(g, i, sid, recommended, result, s):
    """Apply an agent-rollout verdict to one step. Never reopens done/N-A. Never reverts partial back to todo.
    Returns a patch dict or None."""
    cur = (s.get('Status') or 'todo').strip()
    if cur in ('done', 'skipped'):
        return None
    patch, ev = {}, None
    if recommended == 'done':
        patch = {'Status': 'done', 'StatusBy': WHO, 'StatusAtIso': now(), 'BotQueue': 'completed'}
        ev = f'status → done ({result})'
    elif recommended == 'partial' and cur in ('todo', 'in_progress'):
        patch = {'Status': 'partial', 'StatusBy': WHO, 'StatusAtIso': now(), 'BotQueue': 'completed'}
        ev = f'status → partial ({result})'
    if result and result != (s.get('BotResult') or ''):
        patch['BotResult'] = str(result)[:60000]
        if not ev:
            ev = 'result updated'
    if not patch:
        return None
    patch.update(UpdatedByName=WHO, UpdatedAtIso=now())

    def go():
        cur_s = step(g, i['OnbInstanceId'], sid)
        g.update('steps', cur_s, patch)
    with_retry(go)
    if ev:
        event(g, i['OnbInstanceId'], sid, ev)
    s.update(patch)
    return patch


def check_viewed_agents(g, iid=None, dry_run=False):
    """Recount Atera/Cynet for open agent-check steps on onboardings currently being viewed (or Refresh).
    Writes the machine list and applies recommended status. Never raises out to the watcher."""
    insts = {x['OnbInstanceId']: x for x in g.items('instances')}
    if iid and iid not in insts:
        raise SystemExit(f'no instance {iid}')
    allrows = {}
    for r in g.items('steps'):
        allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
    allrows = drop_cynet_rows(g, allrows)
    checked, skipped, updated, errors = [], [], [], []
    changed_ids = []
    for k, i in insts.items():
        if iid and k != iid:
            continue
        rows = allrows.get(k, {})
        ok, why = agent_check_reason(i, rows)
        rec = {'instance': k, 'name': i.get('Title'), 'reason': why, 'open_steps': open_agent_steps(rows)}
        if not ok:
            skipped.append(rec)
            continue
        rec['outcome'] = 'would_check' if dry_run else 'checked'
        if dry_run:
            checked.append(rec)
            continue
        try:
            out = agent_rollout_cmd(g, k, which=None, write_detail=True, apply_status=True)
            rec.update(atera_count=out.get('atera_count'), cynet_count=out.get('cynet_count'),
                       expected=out.get('expected'), checked_at=out.get('checked_at'),
                       status_updates=out.get('status_updates') or [])
            if rec['status_updates']:
                updated.append({'instance': k, 'updates': rec['status_updates']})
                changed_ids.append(k)
            checked.append(rec)
        except (Exception, SystemExit) as e:
            rec['outcome'] = 'error'
            rec['error'] = str(e)[:300]
            errors.append(rec)
    if changed_ids and not dry_run:
        for k in changed_ids:
            try:
                ticket_sync_all(g, iid=k, dry_run=False)
            except (Exception, SystemExit):
                pass
    return {'ok': not errors, 'dry_run': dry_run, 'checked': checked, 'updated': updated, 'skipped': skipped, 'errors': errors}


def check_viewed_handoff(g, iid=None, dry_run=False):
    """Poll find-it-document for open nc-3.handoff steps only while the guide is being viewed (or Refresh).
    If the document is found, queue the step once for the runner to file it. Never raises out to the watcher."""
    insts = {x['OnbInstanceId']: x for x in g.items('instances')}
    if iid and iid not in insts:
        raise SystemExit(f'no instance {iid}')
    allrows = {}
    for r in g.items('steps'):
        allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
    allrows = drop_cynet_rows(g, allrows)
    checked, queued, skipped, errors = [], [], [], []
    for k, i in insts.items():
        if iid and k != iid:
            continue
        rows = allrows.get(k, {})
        ok, why = handoff_check_reason(i, rows)
        rec = {'instance': k, 'name': i.get('Title'), 'reason': why}
        if not ok:
            skipped.append(rec)
            continue
        rec['outcome'] = 'would_check' if dry_run else 'checked'
        if dry_run:
            checked.append(rec)
            continue
        try:
            out = find_it_document_cmd(g, k)
            rec['found'] = bool(out.get('found'))
            rec['waiting'] = out.get('waiting')
            s = rows.get('nc-3.handoff')
            ts = now()
            detail_obj = parse_detail_obj(s) or {}
            detail_obj['checked_at'] = ts
            patch = {'Detail': json.dumps(detail_obj, ensure_ascii=False), 'UpdatedByName': WHO, 'UpdatedAtIso': ts}
            if out.get('found'):
                tid = out.get('ticket_id')
                result = 'found' + (f' on Atera ticket #{tid}' if tid else '')
                patch['BotResult'] = result[:60000]
                if (s.get('BotQueue') or '').strip() not in ('queued', 'running', 'completed'):
                    patch['BotQueue'] = 'queued'
                    rec['outcome'] = 'queued'
                    queued.append({'instance': k, 'step': 'nc-3.handoff', 'result': result})
            def go(iid=k, patch=patch):
                cur = step(g, iid, 'nc-3.handoff')
                g.update('steps', cur, patch)
            with_retry(go)
            if s is not None:
                s.update(patch)
            checked.append(rec)
        except (Exception, SystemExit) as e:
            rec['outcome'] = 'error'
            rec['error'] = str(e)[:300]
            errors.append(rec)
    return {'ok': not errors, 'dry_run': dry_run, 'checked': checked, 'queued': queued, 'skipped': skipped, 'errors': errors}


def watch_customer_requests(A):
    """Loop forever (or --rounds times, for tests): process 'New customer' requests every A.every seconds.
    A failure in one round (network, Graph, Atera, a token error that would normally exit) is logged and retried next round."""
    every, n, g = max(30, A.every), 0, None
    print(json.dumps({'ts': now(), 'watching': 'customer requests and auto-queue', 'every_seconds': every, 'dry_run': A.dry_run}), flush=True)
    while True:
        n += 1
        try:
            g = g or Graph()
            r = process_customer_requests(g, dry_run=A.dry_run, max_creates=A.max)
            if r.get('results'): print(json.dumps(dict(r, ts=now())), flush=True)
        except (Exception, SystemExit) as e:   # Graph.token() exits on a sign-in error; a service must keep running
            g = None
            print(json.dumps({'ts': now(), 'ok': False, 'error': str(e)[:400]}), flush=True)
        try:   # keep the + New client form's name directory fresh (a failure never blocks the rest of the round)
            g = g or Graph()
            dr = refresh_directory(g, dry_run=A.dry_run)
            if dr.get('refreshed'): print(json.dumps(dict(dr, ts=now(), watching='name-directory')), flush=True)
        except (Exception, SystemExit) as e:
            print(json.dumps({'ts': now(), 'ok': False, 'directory_error': str(e)[:300]}), flush=True)
        try:
            g = g or Graph()
            aq = auto_queue_steps(g, dry_run=A.dry_run)
            if aq.get('queued') or aq.get('needs_input') or aq.get('ticket_sync'):
                print(json.dumps(dict(aq, ts=now(), watching='auto-queue')), flush=True)
        except (Exception, SystemExit) as e:
            g = None
            print(json.dumps({'ts': now(), 'ok': False, 'auto_queue_error': str(e)[:400]}), flush=True)
        try:
            g = g or Graph()
            ch = check_viewed_agents(g, dry_run=A.dry_run)
            if ch.get('checked') or ch.get('updated'):
                print(json.dumps(dict(ch, ts=now(), watching='agent-checks')), flush=True)
        except (Exception, SystemExit) as e:
            g = None
            print(json.dumps({'ts': now(), 'ok': False, 'agent_check_error': str(e)[:400]}), flush=True)
        try:   # NB-40 hourly Atera endpoint discovery (runs at most once an hour; a failure never blocks the rest of the round)
            g = g or Graph()
            dd = discover_atera_endpoints(g, dry_run=A.dry_run)
            if dd.get('ran'): print(json.dumps(dict(dd, ts=now(), watching='atera-discovery')), flush=True)
        except (Exception, SystemExit) as e:
            g = None
            print(json.dumps({'ts': now(), 'ok': False, 'discovery_error': str(e)[:300]}), flush=True)
        try:
            g = g or Graph()
            ho = check_viewed_handoff(g, dry_run=A.dry_run)
            if ho.get('checked') or ho.get('queued'):
                print(json.dumps(dict(ho, ts=now(), watching='handoff-checks')), flush=True)
        except (Exception, SystemExit) as e:
            g = None
            print(json.dumps({'ts': now(), 'ok': False, 'handoff_check_error': str(e)[:400]}), flush=True)
        if A.rounds and n >= A.rounds: return
        try: time.sleep(every)
        except KeyboardInterrupt: return



ATERA_CHECK = pathlib.Path('/workspace/onboarding/atera_check.py')
DOCS_DIR = pathlib.Path('/workspace/onboarding/state/docs')


def atera():
    """Load the read-only Atera helper that owns the key handling. Never print the token."""
    import importlib.util
    spec = importlib.util.spec_from_file_location('atera_check', ATERA_CHECK)
    m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m); return m


def find_it_document_cmd(g, iid, dest=''):
    i = instance(g, iid)
    cid, st = atera_info(i)
    if st != 'ready' or not str(cid).isdigit():
        return {'found': False, 'waiting': False, 'reason': 'no_atera_customer',
                'instance': i.get('OnbInstanceId'), 'atera_customer_id': cid, 'atera_status': st}
    dest_dir = pathlib.Path(dest) if dest else (DOCS_DIR / i['OnbInstanceId'])
    out = atera().find_it_document(int(cid), after_iso=i.get('CreatedAtIso'), dest_dir=dest_dir)
    out['instance'] = i.get('OnbInstanceId')
    return out

def expected_machines(notes):
    """Latest 'Machines supported' value from the Customer details block in instance notes."""
    n = None
    for m in re.finditer(r'(?m)^Machines supported:\s*(\d+)\s*$', notes or ''):
        n = int(m.group(1))
    return n


def agent_result_text(label, count, expected):
    fmt = 'unknown' if count is None else str(int(count))
    return f'{label} {fmt}/{expected}'


def agent_verdict(count, expected):
    """Single-product check (Atera or Cynet). (recommended_status, reason).
    Zero agents stay waiting (todo, leave the step queued). Unknown (None) cannot be done: partial with reason unknown."""
    if expected is None or expected < 1:
        return 'needs_input', 'no_expected'
    if count is None:
        return 'partial', 'unknown'
    if count <= 0:
        return 'todo', 'waiting'  # stay todo; quiet re-check
    if count >= expected:
        return 'done', 'complete'
    return 'partial', 'partial'


def cynet_endpoint_count(site_name):
    """Read-only count of Cynet endpoints in the AlphaCIS Clients GROUP whose name equals the Atera customer name exactly
    (bot/cynet_api.py group_endpoint_count / endpoint_count; None when the group does not exist yet or the helper is missing).
    Returns (count or None, reason). Never prints secrets."""
    path = pathlib.Path(__file__).resolve().parent / 'cynet_api.py'
    if not path.exists():
        return None, 'cynet_api_missing'
    try:
        import importlib.util
        spec = importlib.util.spec_from_file_location('cynet_api_onb', path)
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        fn = (getattr(m, 'group_endpoint_count', None) or getattr(m, 'endpoint_count', None)
              or getattr(m, 'site_endpoint_count', None) or getattr(m, 'count_endpoints', None)
              or getattr(m, 'device_count', None))
        if not callable(fn):
            return None, 'cynet_count_not_implemented'
        n = fn(site_name)
        if n is None:
            return None, 'cynet_unknown'
        return int(n), 'ok'
    except Exception:
        return None, 'cynet_error'


MACHINE_KEYS = ('machine', 'atera', 'cynet', 'online', 'last_seen', 'missing', 'os')


def norm_hostname(name):
    """Case-insensitive hostname with the DNS domain stripped (ALLEN-LAPTOP.corp.local -> allen-laptop)."""
    s = str(name or '').strip().rstrip('.')
    if not s:
        return ''
    if '.' in s:
        s = s.split('.', 1)[0]
    return s.casefold()


def _parse_seen(s):
    if not s:
        return None
    t = str(s).strip()
    if t.endswith('Z'):
        t = t[:-1] + '+00:00'
    try:
        d = datetime.datetime.fromisoformat(t)
    except ValueError:
        return None
    if d.tzinfo is None:
        d = d.replace(tzinfo=datetime.timezone.utc)
    return d.astimezone(datetime.timezone.utc)


def slim_atera_agents(info):
    """Safe Atera agent rows: machine, online, last_seen, os. Drops IPs, ids, serials, and users."""
    rows = []
    for a in (info or {}).get('agents') or []:
        name = (a.get('MachineName') or '').strip()
        if not name:
            continue
        online = a.get('Online')
        rows.append({
            'machine': name,
            'online': None if online is None else bool(online),
            'last_seen': a.get('LastSeen'),
            'os': a.get('OS') or a.get('OSType') or None,
        })
    return rows


def slim_cynet_hosts(hosts):
    """Safe Cynet host rows: machine, last_seen, status. Accepts group_hosts() or raw HostName dicts."""
    rows = []
    for h in hosts or []:
        name = (h.get('name') or h.get('HostName') or h.get('Name') or '').strip()
        if not name:
            continue
        rows.append({
            'machine': name,
            'last_seen': h.get('last_seen') or h.get('LastSeen'),
            'status': h.get('status') or h.get('Status') or None,
        })
    return rows


def merge_machine_list(atera_rows, cynet_rows, cynet_known=True):
    """Union of Atera and Cynet hosts, matched by norm_hostname. No IPs, tokens, or secrets."""
    buckets, order = {}, []

    def bucket(name):
        key = norm_hostname(name)
        if not key:
            return None
        if key not in buckets:
            buckets[key] = {
                'machine': name, 'atera': False, 'cynet': False,
                'online': None, 'last_seen': None, 'os': None, '_seen': None,
            }
            order.append(key)
        return buckets[key]

    def take_seen(b, raw):
        seen = _parse_seen(raw)
        if seen and (b['_seen'] is None or seen > b['_seen']):
            b['_seen'] = seen
            b['last_seen'] = raw
        elif not b['last_seen'] and raw:
            b['last_seen'] = raw

    for a in atera_rows or []:
        b = bucket(a.get('machine'))
        if not b:
            continue
        b['atera'] = True
        if a.get('online') is not None:
            b['online'] = bool(a.get('online'))
        if a.get('os'):
            b['os'] = a.get('os')
        take_seen(b, a.get('last_seen'))
    for c in cynet_rows or []:
        b = bucket(c.get('machine') or c.get('name') or c.get('HostName'))
        if not b:
            continue
        b['cynet'] = True
        if b['online'] is None and c.get('status') not in (None, ''):
            st = str(c.get('status')).strip().casefold()
            if st in ('online', 'active', 'connected', 'true', '1'):
                b['online'] = True
            elif st in ('offline', 'disconnected', 'inactive', 'false', '0'):
                b['online'] = False
        take_seen(b, c.get('last_seen'))
    machines = []
    for key in order:
        b = buckets[key]
        b.pop('_seen', None)
        if b['atera'] and not b['cynet'] and cynet_known:
            b['missing'] = 'cynet'
        elif b['cynet'] and not b['atera']:
            b['missing'] = 'atera'
        else:
            b['missing'] = ''
        if not b.get('os'):
            b.pop('os', None)
        machines.append({k: b[k] for k in MACHINE_KEYS if k in b})
    return machines


def cynet_group_hosts(site_name):
    """Read-only host list for the AlphaCIS Clients group named exactly site_name.
    Returns (rows or None, reason). rows is None when the group is missing or the helper cannot be used."""
    path = pathlib.Path(__file__).resolve().parent / 'cynet_api.py'
    if not path.exists():
        return None, 'cynet_api_missing'
    try:
        import importlib.util
        spec = importlib.util.spec_from_file_location('cynet_api_hosts_onb', path)
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        fn = getattr(m, 'group_hosts', None)
        if not callable(fn):
            return None, 'cynet_hosts_not_implemented'
        hs = fn(site_name)
        if hs is None:
            return None, 'cynet_unknown'
        return slim_cynet_hosts(hs), 'ok'
    except Exception:
        return None, 'cynet_error'


def sanitize_machines(machines):
    """Keep only the safe per-machine fields. Drop anything else (IPs, ids, tokens)."""
    out = []
    for m in machines or []:
        if not isinstance(m, dict):
            continue
        row = {k: m.get(k) for k in MACHINE_KEYS if k in m}
        row['machine'] = str(row.get('machine') or '')
        if not row['machine']:
            continue
        for flag in ('atera', 'cynet', 'online'):
            if flag in row and row[flag] is not None:
                row[flag] = bool(row[flag])
        if row.get('missing') not in ('atera', 'cynet', ''):
            row['missing'] = ''
        for k in ('last_seen', 'os', 'status'):
            if k in row and isinstance(row[k], (dict, list)):
                row.pop(k, None)
            elif k in row and row[k] is not None:
                row[k] = str(row[k])
        if not row.get('os'):
            row.pop('os', None)
        out.append(row)
    return out


def apply_machine_detail(s, machines, checked_at):
    """Merge machines + checked_at into a step's Detail JSON, preserving checklist and other keys."""
    obj = parse_detail_obj(s)
    obj['machines'] = sanitize_machines(machines)
    obj['checked_at'] = checked_at
    return json.dumps(obj, ensure_ascii=False)


def write_machine_detail(g, i, machines, checked_at, steps=None):
    """Write the machine list onto nc-4.2 and nc-3.agents. Does not change Status, queue, or BotResult."""
    written = []
    want = tuple(steps) if steps else PARTIAL_OK_STEPS
    have = {s.get('StepId'): s for s in steps_of(g, i.get('OnbInstanceId'))}
    for sid in want:
        s = have.get(sid)
        if not s:
            continue
        detail_json = apply_machine_detail(s, machines, checked_at)
        g.update('steps', s, {'Detail': detail_json, 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
        written.append(sid)
    return written


def _atera_counts(g, i):
    """Shared read-only Atera lookup for agent-rollout. Returns a base out dict; may set recommended/reason and skip counts."""
    expected = expected_machines(i.get('Notes'))
    cid, st = atera_info(i)
    out = {'ok': True, 'instance': i.get('OnbInstanceId'), 'expected': expected,
           'atera_customer_id': cid, 'atera_status': st, 'atera_count': None, 'cynet_count': None,
           'atera_name': None, 'recommended': None, 'waiting': False, 'reason': '', 'result': '',
           'machines': [], 'checked_at': now(), 'writes': False}
    if st != 'ready' or not str(cid or '').isdigit():
        out.update(recommended=None, reason='no_atera_customer')
        return out
    try:
        info = atera().cmd_customer(str(cid))
        atera_rows = slim_atera_agents(info)
        atera_n = int(info.get('agent_count') if info.get('agent_count') is not None else len(atera_rows) or 0)
        name = ((info.get('customer') or {}).get('CustomerName') or '').strip()
        out.update(atera_count=atera_n, atera_name=name or None, atera_online=info.get('online'))
    except Exception:
        out.update(recommended='needs_input', reason='atera_error', result='Could not read Atera agents.')
        return out
    if cynet_hidden(i):   # Best Fit IT: Cynet removed from the tool, machine list is Atera only, Cynet is not read
        out['machines'] = merge_machine_list(atera_rows, [], cynet_known=False)
        out['checked_at'] = now()
        if expected is None:
            out.update(recommended='needs_input', reason='no_expected',
                       result='Add Machines supported in Client & agreement so the agent count can be compared.')
            return out
        return out
    gname = cynet_group_name(i, name) if name else name
    cynet_rows, cynet_why = cynet_group_hosts(gname) if name else (None, 'no_atera_name')
    # Fall back to the count-only hook when the host list helper is missing (tests stub this).
    if cynet_why in ('cynet_hosts_not_implemented', 'cynet_api_missing', 'cynet_error'):
        cynet_n, count_why = cynet_endpoint_count(gname) if name else (None, cynet_why)
        cynet_why = count_why
        cynet_rows = []
        cynet_known = count_why == 'ok'
    else:
        cynet_n = None if cynet_rows is None else len(cynet_rows)
        cynet_known = cynet_why == 'ok'
        cynet_rows = slim_cynet_hosts(cynet_rows or [])
    out['cynet_count'] = cynet_n
    out['cynet_reason'] = cynet_why
    out['machines'] = merge_machine_list(atera_rows, cynet_rows, cynet_known=cynet_known)
    out['checked_at'] = now()
    if expected is None:
        out.update(recommended='needs_input', reason='no_expected',
                   result='Add Machines supported in Client & agreement so the agent count can be compared.')
    return out


PUSH_RETRY_AFTER = datetime.timedelta(hours=12)   # a machine we already pushed to is not targeted again until this long has passed without it showing up in the Cynet group


def _pushed_map(g, iid):
    """{machine: iso} of machines the Cynet push (nc-3.3) was already sent to (kept in that step's Detail JSON as 'pushed')."""
    try:
        return dict(parse_detail_obj(step(g, iid, 'nc-3.3')).get('pushed') or {})
    except (Exception, SystemExit):
        return {}


def cynet_targets_cmd(g, iid, mark_pushed=False):
    """Read-only (unless --mark-pushed) deployment target list for nc-3.3: the machines Atera currently shows under THIS instance's Atera customer id
    that are not yet in the client's Cynet group and were not pushed to in the last 12 hours. Verifies the Atera customer name matches the instance name.
    It is stateless about the machine list, so it can be re-run any time new Atera agents appear (hourly discovery, Refresh): only the new ones come back.
    --mark-pushed records the returned targets in nc-3.3's Detail ('pushed') after the runner has dispatched the install. No IPs, ids or secrets."""
    i = instance(g, iid)
    s3 = step(g, iid, CYNET_PUSH_STEP); req = cynet_push_request(s3)
    if not cynet_push_master():
        return {'ok': False, 'instance': iid, 'name': i.get('Title'), 'targets': [], 'reason': 'cynet_push_disabled: the master switch ONB_CYNET_PUSH is off; nothing may be pushed to any client, not even on demand.'}
    if cynet_manual(i) and not req:
        return {'ok': False, 'instance': iid, 'name': i.get('Title'), 'targets': [], 'reason': 'manual_install: this client\'s Cynet install is MANUAL and nobody requested a push. Never push or deploy; the team installs by hand and ticks the machines on nc-3.3.'}
    if req and not policy(req.get('email'), g).get('ok'):
        return {'ok': False, 'instance': iid, 'name': i.get('Title'), 'targets': [], 'reason': 'requester_not_allowed: only @alphacis.com users and tenant guests may request a push (' + policy(req.get('email'), g).get('why', '') + ')'}
    if not cynet_script_ready(iid):
        return {'ok': False, 'instance': iid, 'name': i.get('Title'), 'targets': [], 'reason': 'install_script_missing: run botctl cynet-finish first (nc-3.1 generates the install command); never push without it'}
    out = _atera_counts(g, i)
    res = {'ok': True, 'instance': iid, 'name': i.get('Title'), 'atera_customer_id': out.get('atera_customer_id'), 'atera_name': out.get('atera_name'),
           'atera_count': out.get('atera_count'), 'cynet_count': out.get('cynet_count'), 'cynet_reason': out.get('cynet_reason'), 'targets': [], 'already_in_cynet': [], 'recently_pushed': []}
    if out.get('reason') in ('no_atera_customer', 'atera_error'):
        return dict(res, ok=False, reason=out.get('reason'))
    a, b = _norm_name(i.get('Title')), _norm_name(out.get('atera_name'))
    res['name_matches'] = bool(a and a == b)
    if not res['name_matches']:
        return dict(res, ok=False, reason='name_mismatch: the Atera customer under this id is not named like this onboarding; do not deploy, set needs_input')
    known = out.get('cynet_reason') == 'ok'
    pushed = _pushed_map(g, iid)
    wanted = {_norm_name(x) for x in (req or {}).get('devices', [])}
    if req:   # ON-DEMAND: only the requested devices, intersected with what Atera shows now, minus the ones already in the Cynet group (no 12 h pause: a person asked)
        res['on_demand'] = {k: req.get(k) for k in ('id', 'scope', 'by', 'at', 'devices')}
        res['requested_not_in_atera'] = [d for d in req.get('devices', []) if _norm_name(d) not in {_norm_name(m.get('machine')) for m in (out.get('machines') or []) if m.get('atera')}]
    for m in out.get('machines') or []:
        if not m.get('atera'):
            continue
        if req and _norm_name(m.get('machine')) not in wanted:
            continue
        row = {'machine': m.get('machine'), 'online': m.get('online')}
        t = parse_iso_dt(pushed.get(m.get('machine') or ''))
        if known and m.get('cynet'):
            res['already_in_cynet'].append(row)
        elif t and not req and now_dt() - t < PUSH_RETRY_AFTER:
            res['recently_pushed'].append(row)
        else:
            res['targets'].append(row)
    res['cynet_known'] = known
    res['note'] = ('Deploy only to targets[] (the machines under this Atera customer id). Offline machines get it when they check in.'
                   + ('' if known else ' Cynet group hosts could not be read, so every Atera machine is listed.'))
    if mark_pushed and res['targets']:
        cur = step(g, iid, 'nc-3.3'); obj = parse_detail_obj(cur); pm = dict(obj.get('pushed') or {})
        for r in res['targets']: pm[r['machine']] = now()
        obj['pushed'] = pm
        g.update('steps', cur, {'Detail': json.dumps(obj, ensure_ascii=False), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
        res['marked_pushed'] = len(res['targets'])
        if req:   # --mark-pushed also closes an on-demand request (same bookkeeping as cynet-push-done)
            res['on_demand_closed'] = cynet_push_done_cmd(g, iid, machines=[r['machine'] for r in res['targets']]).get('ok')
    return res


def mach_item_id(name):
    return 'm-' + (_norm_name(name)[:60] or 'machine')


def cynet_manual_sync(g, iid=None, dry_run=False, fresh=False):
    """Manual-install clients (instance flag 'Cynet install: manual'): keep nc-3.3's checklist in step with the machines Atera shows right now.
    One checklist item per Atera machine (Detail.checklist_items, unticked when new; ticks / N/A are kept in Detail.checklist). A machine that shows up later is added as a
    new unticked box and re-opens a finished step. When every box is ticked or N/A (and nc-3.1 is complete) the step is marked done. Also clears any leftover queue
    on nc-3.3 so Grokbot never pushes. Never deploys; read-only against Atera and Cynet."""
    out = []
    insts = {x['OnbInstanceId']: x for x in g.items('instances')}
    allrows = {}
    for r in g.items('steps'): allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
    allrows = drop_cynet_rows(g, allrows)
    for k, i in insts.items():
        if (iid and k != iid) or i.get('Archived') or not cynet_manual(i): continue
        rows = allrows.get(k, {}); s3 = rows.get(CYNET_PUSH_STEP)
        if not s3 or not cynet_anytime(i.get('Track'), rows) or not atera_linked(i): continue
        rec = {'instance': k, 'name': i.get('Title')}
        if (s3.get('Status') or 'todo') == 'skipped': continue   # N/A: nothing to tick
        n, names = atera_agents_cached(atera_info(i)[0], fresh=fresh)
        if n is None:
            rec['outcome'] = 'could not read Atera agents'; out.append(rec); continue
        obj = parse_detail_obj(s3); cur_items = [x for x in (obj.get('checklist_items') or []) if isinstance(x, dict) and x.get('id')]
        have = {x['id'] for x in cur_items}
        add = []
        for nm in sorted(set(names), key=str.lower):
            if mach_item_id(nm) not in have:
                add.append({'id': mach_item_id(nm), 'label': nm, 'group': 'Atera machines (install Cynet by hand, then tick)', 'na_hint': 'N/A if this machine is retired or does not need Cynet'})
        items = cur_items + add
        state = obj.get('checklist') if isinstance(obj.get('checklist'), dict) else {}
        # a machine Grokbot pushed to on demand is ticked only once the Cynet agent check (nc-3.agents machines list) sees it in the client's Cynet group
        pushed = obj.get('pushed') if isinstance(obj.get('pushed'), dict) else {}
        seen_cy = {_norm_name(m.get('machine')) for m in (parse_detail_obj(rows.get('nc-3.agents') or {}).get('machines') or []) if isinstance(m, dict) and m.get('cynet') is True}
        autotick = [x['id'] for x in items if state.get(x['id']) not in ('done', 'skipped') and x.get('label') in pushed and _norm_name(x.get('label')) in seen_cy]
        for xid in autotick: state = dict(state, **{xid: 'done'})
        open_n = [x for x in items if state.get(x['id']) not in ('done', 'skipped')]
        st = (s3.get('Status') or 'todo').strip(); bq = (s3.get('BotQueue') or '').strip()
        patch = {}
        if add:
            obj['checklist_items'] = items; patch['Detail'] = json.dumps(obj, ensure_ascii=False)
        if autotick:
            obj['checklist'] = state; patch['Detail'] = json.dumps(obj, ensure_ascii=False)
        rq = cynet_push_request(s3)
        if rq and not cynet_push_master():   # master switch turned off while a request waited: cancel it (nothing may be pushed)
            obj.pop('push_request', None); obj['push_last'] = {'id': rq.get('id'), 'by': rq.get('by'), 'requested_at': rq.get('at'), 'at': now(), 'devices': rq.get('devices'), 'ok': False, 'reason': 'Cynet push disabled (master switch off)'}
            patch['Detail'] = json.dumps(obj, ensure_ascii=False); patch['BotQueue'] = ''; rec['request_cancelled'] = True
        elif bq in ('queued', 'paused') and not rq: patch['BotQueue'] = ''   # an on-demand request keeps its queue
        c1 = rows.get('nc-3.1')
        if items and not open_n and st in ('todo', 'in_progress', 'needs_input') and (not c1 or status_complete('nc-3.1', row=c1)):
            patch.update(Status='done', StatusBy=WHO, StatusAtIso=now(), BotResult=f'Manual Cynet install: all {len(items)} machine(s) ticked or N/A.')
            rec['completed'] = True
        elif open_n and st in ('done', 'partial') and add:
            patch.update(Status='todo', StatusBy=WHO, StatusAtIso=now())
            patch['Notes'] = ((s3.get('Notes') or '') + '\n' + f"[{now()} {WHO}] Reopened: {len(add)} new Atera machine(s) to install by hand.").strip()
            rec['reopened'] = True
        if not patch: continue
        rec.update(outcome='would_update' if dry_run else 'updated', new_machines=[x['label'] for x in add], auto_ticked=len(autotick), total=len(items), open=len(open_n))
        out.append(rec)
        if dry_run: continue
        patch.update(UpdatedByName=WHO, UpdatedAtIso=now())
        def go(k=k, patch=patch):
            cur = step(g, k, CYNET_PUSH_STEP)
            if 'Detail' in patch:   # merge, never clobber ticks / a request written meanwhile
                o2 = parse_detail_obj(cur); pd = json.loads(patch['Detail'])
                if 'checklist_items' in pd: o2['checklist_items'] = pd['checklist_items']
                if autotick: o2['checklist'] = dict(o2.get('checklist') or {}, **{x: 'done' for x in autotick})
                if rec.get('request_cancelled'): o2.pop('push_request', None); o2['push_last'] = pd.get('push_last')
                patch = dict(patch, Detail=json.dumps(o2, ensure_ascii=False))
            g.update('steps', cur, patch)
        with_retry(go)
        event(g, k, CYNET_PUSH_STEP, 'manual Cynet install checklist: ' + (f"{len(add)} machine(s) added" if add else '') + (f"{len(autotick)} pushed machine(s) ticked after Cynet check-in" if autotick else '') + ('; push request cancelled (master switch off)' if rec.get('request_cancelled') else '') + ('; step complete' if rec.get('completed') else ''))
    return {'ok': True, 'dry_run': dry_run, 'manual_clients': out}


def cynet_push_done_cmd(g, iid, machines=None, fail=None):
    """After the runner dispatched an ON-DEMAND push (or failed to): record it and clear the request so a new one can be made.
    Success: every machine in `machines` (default: the request's current targets) is recorded as pushed (Detail.pushed), the request moves to Detail.push_last, nc-3.3's queue is
    set to 'completed' and the step's Status is left alone. Their checklist boxes are NOT ticked here: cynet-manual-sync ticks a pushed machine only after the Cynet agent check
    (nc-3.agents machines list) later sees it in the client's Cynet group; until then the guide shows 'Pushed, waiting for check-in'.
    Failure (--fail "reason", e.g. Atera browser signed out): the request is cleared as failed (reason shown in the guide), queue 'failed', so the person can request again."""
    i = instance(g, iid); cur = step(g, iid, CYNET_PUSH_STEP); req = cynet_push_request(cur)
    if not req: return {'ok': False, 'instance': iid, 'reason': 'no pending on-demand push request'}
    blocked = None
    if fail is None:
        t = cynet_targets_cmd(g, iid)
        if not t.get('ok'): return {'ok': False, 'instance': iid, 'reason': t.get('reason'), 'hint': 'the request was NOT cleared; use --fail "reason" to clear it'}
        atera_names = {_norm_name(m['machine']): m['machine'] for m in t.get('targets', []) + t.get('already_in_cynet', [])}
        # default: the requested devices Atera still shows (a device Cynet already lists is included: the install was dispatched before the check ran)
        want = machines if machines else [m['machine'] for m in t.get('targets', [])]
        reqn = {_norm_name(x) for x in req.get('devices', [])}
        done_list, ignored = [], []
        for m in want:   # only machines that were requested AND that Atera shows under this customer (even if Cynet already lists them: the install was dispatched)
            if _norm_name(m) in reqn and _norm_name(m) in atera_names: done_list.append(atera_names[_norm_name(m)])
            else: ignored.append(m)
    else:
        done_list, ignored = [], []
    def go():
        c = step(g, iid, CYNET_PUSH_STEP); obj = parse_detail_obj(c); r = cynet_push_request(c)
        if not r: return None
        pm = dict(obj.get('pushed') or {})
        for m in done_list: pm[m] = now()
        obj['pushed'] = pm; obj.pop('push_request', None)
        obj['push_last'] = {'id': r.get('id'), 'by': r.get('by'), 'requested_at': r.get('at'), 'at': now(), 'devices': done_list if fail is None else r.get('devices'), 'ok': fail is None, 'reason': (fail or '')[:200]}
        res = (f"On-demand Cynet push for {i.get('Title')} by {r.get('by')}: dispatched to {len(done_list)} machine(s) through Atera; waiting for Cynet check-in." if fail is None
               else f"On-demand Cynet push did NOT run: {fail[:200]}")
        note = ((c.get('Notes') or '') + '\n' + f"[{now()} {WHO}] {res}").strip()
        g.update('steps', c, {'Detail': json.dumps(obj, ensure_ascii=False), 'BotQueue': 'completed' if fail is None else 'failed', 'BotResult': res, 'Notes': note, 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
        return res
    res = with_retry(go)
    event(g, iid, CYNET_PUSH_STEP, 'on-demand Cynet push ' + ('dispatched: ' + ', '.join(done_list)[:160] if fail is None else 'failed: ' + fail[:160]))
    return {'ok': fail is None, 'instance': iid, 'request': req.get('id'), 'pushed': done_list, 'ignored_not_requested_or_not_in_atera': ignored, 'result': res}


def cynet_publish_script_flag(g, iid=None, dry_run=False):
    """Tell the guide (nc-3.3 Detail.cynet_script_ready) whether this client's install script file exists on the box, so the Push Cynet now button can be enabled or explain
    why not. Written only when the value changes; never contains the script. Called by auto-queue every cycle and by cynet-finish."""
    out = []
    insts = {x['OnbInstanceId']: x for x in g.items('instances')}
    allrows = {}
    for r in g.items('steps'): allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
    allrows = drop_cynet_rows(g, allrows)
    for k, i in insts.items():
        if (iid and k != iid) or i.get('Archived'): continue
        s3 = allrows.get(k, {}).get(CYNET_PUSH_STEP)
        if not s3 or not cynet_anytime(i.get('Track'), allrows.get(k, {})): continue
        obj = parse_detail_obj(s3); ready = cynet_script_ready(k)
        if bool(obj.get('cynet_script_ready')) == ready and 'cynet_script_ready' in obj: continue
        out.append({'instance': k, 'cynet_script_ready': ready})
        if dry_run: continue
        def go(k=k, ready=ready):
            c = step(g, k, CYNET_PUSH_STEP); o = parse_detail_obj(c); o['cynet_script_ready'] = ready
            g.update('steps', c, {'Detail': json.dumps(o, ensure_ascii=False)})   # no UpdatedBy/At: this is bookkeeping, not an edit
        with_retry(go)
    return out


# ---------------------------------------------------------------------------------------------------------------------------------------
# NB-44: nc-3.data "Confirm client data is in Atera (contacts and passwords)". Checklist items (catalog): contacts, pw-m365, pw-firewall, pw-nas, pw-domain, pw-wifi.
#   contacts  : ticked by the watcher from the Atera API (GET /contacts filtered by CustomerID: at least one contact; also fills the main-contact line when blank).
#   pw-*      : ticked by `atera-data-apply` from the Passwords tab entries the RUNNER read in the box browser (Name + Username ONLY; password values are never read,
#               passed, stored or printed: any password-like key in --found is discarded). The team can also tick / N/A any item by hand in the guide.
# Status: partial while some items are ticked / N/A, done when every item is ticked or N/A (partial counts as complete for ordering; nothing waits on this step).
# ---------------------------------------------------------------------------------------------------------------------------------------
DATA_ITEMS = ('contacts', 'pw-m365', 'pw-firewall', 'pw-nas', 'pw-domain', 'pw-wifi')
DATA_PW_RULES = (   # (item id, strong regex, weak regex that counts only when no other password category matched)
    ('pw-firewall', r'firewall|fortigate|fortinet|sonicwall|sonic wall|meraki|unifi|ubiquiti|watchguard|pfsense|sophos', None),
    ('pw-wifi', r'wifi|ssid|wireless|\bwlan\b|\bwpa2?\b', None),
    ('pw-m365', r'm365|o365|ms365|office ?365|microsoft|onmicrosoft|entra|azure', r'\boffice\b'),
    ('pw-nas', r'\bnas\b|synology|qnap|diskstation|truenas|\bserver\b|\bsan\b', None),
    ('pw-domain', r'domain admin|domain administrator|active directory|domain controller|\bad\b|\bdc\b', r'administrator'),
)
DATA_SECRET_KEYS = ('password', 'pass', 'pwd', 'secret', 'token', 'key', 'value', 'otp', 'code')


def data_match_entry(name, username):
    """Which expected password items does one Passwords-tab entry (title + username only) satisfy? Simple keyword map, case-insensitive."""
    t = re.sub(r'wi[\s_-]*fi', 'wifi', f'{name or ""} {username or ""}'.lower())
    t = re.sub(r'[^a-z0-9@.\s]', ' ', t)
    hits, weak = [], []
    for item, strong, weakre in DATA_PW_RULES:
        if re.search(strong, t): hits.append(item)
        elif weakre and re.search(weakre, t): weak.append(item)
    return hits or weak


def data_status_for(items, state):
    """('todo'|'partial'|'done', done_count, na_count, total) from the checklist state."""
    n = len(items); done = sum(1 for it in items if state.get(it['id']) == 'done'); na = sum(1 for it in items if state.get(it['id']) == 'skipped')
    if n and done + na == n: return 'done', done, na, n
    if done + na: return 'partial', done, na, n
    return 'todo', done, na, n


def data_result_text(done, na, n):
    return f'Atera data {done + na}/{n}' + (f' ({na} N/A)' if na else '') if done + na < n else f'Atera data complete: {done} found or ticked' + (f', {na} N/A' if na else '')


def data_apply_status(patch, s, items, state, extra_result=None):
    """Add Status / BotResult to `patch` so the step status follows the checklist (never touches N/A-whole-step or needs_input)."""
    cur = (s.get('Status') or 'todo').strip()
    new, done, na, n = data_status_for(items, state)
    if cur in ('skipped', 'needs_input', 'in_progress'): return None
    if new != cur and not (cur == 'todo' and new == 'todo'):
        patch.update(Status=new, StatusBy=WHO, StatusAtIso=now())
    if new != 'todo': patch['BotResult'] = data_result_text(done, na, n) + (extra_result or '')
    return new


def atera_data_def(g, i, s):
    return checklist_def(detail(catalog(), i.get('Track'), s, legacy_catalog()), s, i)


CONTACTS_CACHE = pathlib.Path(os.environ.get('ONB_ATERA_CONTACTS_CACHE') or '/workspace/onboarding/state/atera-contacts-cache.json')
CONTACTS_TTL = 55 * 60
ATERA_429_WAIT = int(os.environ.get('ONB_ATERA_429_WAIT_SECONDS') or 60)


def _atera_get_retry(a, path, tries=4):
    """One Atera GET that shares the account's rate limit politely: on HTTP 429 wait 60 s (ONB_ATERA_429_WAIT_SECONDS) and retry, up to `tries` attempts."""
    import urllib.error
    for n in range(tries):
        try: return a.get(path)
        except urllib.error.HTTPError as e:
            if e.code != 429 or n == tries - 1: raise
            time.sleep(ATERA_429_WAIT)
        except RuntimeError as e:   # atera_ticket.live_request wraps the status in the message
            if ' 429 ' not in str(e) or n == tries - 1: raise
            time.sleep(ATERA_429_WAIT)


def _atera_contacts_all(a):
    """Every contact, 50 per page, 429-safe. (GET /contacts has no usable CustomerID filter, so ONE bulk read is filtered by CustomerID here and shared by every client.)"""
    if not hasattr(a, 'get'): return a.paged('/contacts')
    out, page = [], 1
    while True:
        d = _atera_get_retry(a, f'/contacts?page={page}&itemsInPage=50')
        out += d.get('items', [])
        if page >= (d.get('totalPages') or 1): return out
        page += 1


def contacts_cache_age():
    try: return time.time() - float(json.loads(CONTACTS_CACHE.read_text()).get('ts', 0))
    except Exception: return None


def atera_contacts_by_customer(fresh=False, fetch=True):
    """{customer_id(str): {'total': n, 'primary': m, 'pick': {'name','email','primary'} | None}} from ONE paged GET /contacts (archived contacts skipped), filtered by CustomerID.
    File cache ~55 min; the hourly discovery (fresh=True) is the one regular cost. 'pick' is the contact the guide shows as the main contact: the first one marked as the contact person
    (IsContactPerson) that has an e-mail address, otherwise the first one with an e-mail. Name and e-mail only: no phones, no other fields are kept.
    fetch=False: cache only (None when there is no usable cache) so the per-minute watcher never calls Atera for this."""
    if not fresh:
        try:
            c = json.loads(CONTACTS_CACHE.read_text())
            if c.get('v') == 2 and time.time() - float(c.get('ts', 0)) < CONTACTS_TTL: return c.get('by') or {}
        except Exception: pass
        if not fetch: return None
    a = atera(); by = {}
    for x in _atera_contacts_all(a):
        if x.get('Archived'): continue
        k = str(x.get('CustomerID')); d = by.setdefault(k, {'total': 0, 'primary': 0, 'pick': None, '_p': None, '_f': None})
        d['total'] += 1; prim = bool(x.get('IsContactPerson')); d['primary'] += 1 if prim else 0
        email = (x.get('Email') or '').strip()
        if re.match(r'^[^@\s]+@[^@\s]+\.[^@\s]+$', email):
            nm = ' '.join(t for t in ((x.get('Firstname') or '').strip(), (x.get('Lastname') or '').strip()) if re.search(r'\w', t)) or email
            cand = {'name': nm, 'email': email, 'primary': prim}
            if prim and d['_p'] is None: d['_p'] = cand
            if d['_f'] is None: d['_f'] = cand
    for d in by.values(): d['pick'] = d.pop('_p') or d.pop('_f'); d.pop('_f', None)
    for d in by.values(): d.pop('_p', None)
    try:
        CONTACTS_CACHE.parent.mkdir(parents=True, exist_ok=True); CONTACTS_CACHE.write_text(json.dumps({'v': 2, 'ts': time.time(), 'by': by}))
    except OSError: pass
    return by


MAIN_CONTACT_HEAD = 'Main contact from Atera'


def notes_main_contact(notes):
    """(name, email, atera_line) the guide would show as the primary contact from a person: the 'New customer request' Contact line, the latest confirmed 'Customer details' block
    (Primary contact / Primary contact email), exactly like the app's profileOf. Atera-sourced notes are ignored here; atera_line is the latest 'Main contact from Atera' Contact line."""
    raw = (notes or ''); heads = list(NOTE_HEAD_RE.finditer(raw)); name = email = ''; at_line = ''
    for n, h in enumerate(heads):
        body = raw[h.end(): heads[n + 1].start() if n + 1 < len(heads) else len(raw)].strip('\n')
        lines = [l for l in body.split('\n')]
        first = next((l.strip() for l in lines if l.strip()), '')
        if first.startswith('New customer request'):
            for l in lines:
                m = re.match(r'^Contact:\s*(.*?)\s*(?:<([^>]+)>)?\s*$', l)
                if m:
                    if m.group(1) and not name: name = m.group(1)
                    if m.group(2) and not email: email = m.group(2)
        elif first.startswith('Customer details'):
            name = email = ''
            for l in lines[1:]:
                m = re.match(r'^(Primary contact|Primary contact email):\s*(.*)$', l.strip())
                if m:
                    if m.group(1) == 'Primary contact': name = m.group(2).strip()
                    else: email = m.group(2).strip()
        elif first.startswith(MAIN_CONTACT_HEAD):
            for l in lines:
                m = re.match(r'^Contact:\s*(.*)$', l)
                if m: at_line = m.group(1).strip()
    return name, email, at_line


def atera_main_contact_fill(g, k, i, c, dry_run=False):
    """Fill the instance's main-contact line from the Atera contact (name and e-mail only; NOTHING is created or changed in Atera). Only when no person gave one
    (or one half is blank and the Atera contact matches the half that is there); a contact a person typed is never overwritten. Appends a stamped note
    'Main contact from Atera' with a 'Contact: Name <email>' line that the guide's profile reads, and says which rule picked it. Returns a short record or None."""
    pick = (c or {}).get('pick')
    if not pick: return None
    name, email, at_line = notes_main_contact(i.get('Notes'))
    pn, pe = pick['name'], pick['email']
    same_name = bool(name) and name.strip().lower() == pn.strip().lower(); same_email = bool(email) and email.strip().lower() == pe.strip().lower()
    if not ((not name and not email) or (not email and same_name) or (not name and same_email)): return None
    line = f'{pn} <{pe}>'
    if at_line.lower() == line.lower(): return None
    how = 'marked as the contact person in Atera' if pick.get('primary') else 'none of the contacts is marked as the contact person in Atera, so the first one with an e-mail was used'
    rec = {'instance': k, 'name': i.get('Title'), 'main_contact': line, 'rule': 'primary' if pick.get('primary') else 'first'}
    if dry_run: return dict(rec, outcome='would_fill')
    def go():
        cur = instance(g, k); raw = (cur.get('Notes') or '').rstrip()
        note = f'[{now()} {WHO}] {MAIN_CONTACT_HEAD} (hourly check; read-only, nothing was created in Atera)\nContact: {line}\nPicked from {c.get("total")} Atera contact(s): {how}.'
        g.update('instances', cur, {'Notes': (raw + '\n' + note).strip(), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
    with_retry(go)
    event(g, k, '', f'Main contact filled from Atera: {line} ({rec["rule"]})')
    return dict(rec, outcome='filled')


def _data_write(g, iid, mutate, what=None):
    """Re-read nc-3.data, let mutate(obj, step) edit the Detail dict and return extra field patch, write it. Merge-safe against ticks the team makes meanwhile."""
    def go():
        c = step(g, iid, DATA_CHECK_STEP); obj = parse_detail_obj(c); extra = mutate(obj, c) or {}
        f = {'Detail': json.dumps(obj, ensure_ascii=False)}; f.update(extra)
        g.update('steps', c, f); return c
    r = with_retry(go)
    if what: event(g, iid, DATA_CHECK_STEP, what)
    return r


def atera_data_sync(g, iid=None, dry_run=False, fresh=False, fetch=True):
    """Contacts (cheap, no browser): for every active New Client onboarding with an Atera link (1) fill the main-contact line from the Atera contact when nobody has typed one,
    (2) tick the Contacts item of nc-3.data when Atera has at least one contact for the customer, (3) keep nc-3.data's Status in line with its checklist (partial / done),
    whoever ticked the boxes. Never unticks, never writes to Atera. Atera is read only if some active client still needs something (an unticked Contacts item or a blank
    main contact) and the 55-minute cache is stale: the hourly discovery calls this with fresh=True; the per-minute watcher passes fetch=False (cache only)."""
    out = []
    insts = {x['OnbInstanceId']: x for x in g.items('instances')}
    allrows = {}
    for r in g.items('steps'): allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
    allrows = drop_cynet_rows(g, allrows)
    cby = None; err = None
    todo = [(k, i) for k, i in insts.items() if not ((iid and k != iid) or not k or k.startswith('_') or i.get('Archived') or i.get('Track') != 'new-client')]
    def _needs(k, i):
        s = allrows.get(k, {}).get(DATA_CHECK_STEP); n0, e0, at = notes_main_contact(i.get('Notes'))
        tick = bool(s) and (s.get('Status') or 'todo') != 'skipped' and checklist_state_map(s).get('contacts') not in ('done', 'skipped')
        return atera_linked(i) and (tick or (not (n0 and e0) and not at))
    if any(_needs(k, i) for k, i in todo):   # lean: no Atera call at all when every active client already has its Contacts ticked and a main contact
        try: cby = atera_contacts_by_customer(fresh=fresh, fetch=fetch)
        except (Exception, SystemExit) as e: cby = {}; err = str(e)[:100]
    for k, i in todo:
        s = allrows.get(k, {}).get(DATA_CHECK_STEP)
        step_on = bool(s) and (s.get('Status') or 'todo') != 'skipped'
        items = atera_data_def(g, i, s) if step_on else []
        obj = parse_detail_obj(s) if step_on else {}; state = dict(obj.get('checklist') or {}); dc = dict(obj.get('data_check') or {})
        rec = {'instance': k, 'name': i.get('Title')}
        if err: rec['contacts_error'] = err
        changed = False
        if atera_linked(i) and cby is not None:
            c = (cby or {}).get(str(atera_info(i)[0]))
            if c is not None:
                try:
                    mc = atera_main_contact_fill(g, k, i, c, dry_run=dry_run)
                    if mc: rec['main_contact'] = mc['main_contact']; rec['main_contact_rule'] = mc['rule']; rec['main_contact_outcome'] = mc['outcome']
                except (Exception, SystemExit) as e: rec['main_contact_error'] = str(e)[:120]
                if step_on and items:
                    newc = {'total': c['total'], 'primary': c['primary'], 'checked_at': now()}
                    if c.get('pick'): newc['main_contact'] = 'primary' if c['pick'].get('primary') else 'first'
                    old = dc.get('contacts') or {}
                    if old.get('total') != c['total'] or old.get('primary') != c['primary'] or old.get('main_contact') != newc.get('main_contact'):
                        dc['contacts'] = newc; changed = True
                    if c['total'] >= 1 and state.get('contacts') not in ('done', 'skipped'):
                        state['contacts'] = 'done'; changed = True; rec['contacts_ticked'] = True
        if step_on and items:
            patch = {}
            data_apply_status(patch, s, items, state)
            if patch.get('Status') and patch['Status'] != (s.get('Status') or 'todo'): rec['status'] = patch['Status']
            if patch.get('BotResult') and patch['BotResult'] != (s.get('BotResult') or ''): changed = True   # e.g. the checklist grew (Attachments item added): refresh 'Atera data x/y'
            if changed or 'Status' in patch:
                rec['outcome'] = 'would_update' if dry_run else 'updated'
                if not dry_run:
                    def mut(o, c, ticked=bool(rec.get('contacts_ticked')), cinfo=dc.get('contacts'), items=items):
                        ck = dict(o.get('checklist') or {})
                        if ticked and ck.get('contacts') not in ('done', 'skipped'): ck['contacts'] = 'done'
                        o['checklist'] = ck
                        if cinfo: o['data_check'] = dict(o.get('data_check') or {}, contacts=cinfo)
                        p = {}; data_apply_status(p, c, items, ck); p.update(UpdatedByName=WHO, UpdatedAtIso=now()); return p
                    _data_write(g, k, mut, 'Atera data: ' + ('Contacts ticked (Atera has a contact for this client)' if rec.get('contacts_ticked') else 'status follows the checklist') + (f" -> {rec['status']}" if rec.get('status') else ''))
        if len(rec) > 2: out.append(rec)
    return out


def _data_in_business_hours(dt=None):
    import zoneinfo
    t = (dt or datetime.datetime.now(datetime.timezone.utc)).astimezone(zoneinfo.ZoneInfo('America/New_York'))
    lo, hi = (os.environ.get('ONB_DATA_CHECK_HOURS') or '9-17').split('-')
    return t.weekday() < 5 and int(lo) <= t.hour < int(hi)


DATA_MIN_GAP_HOURS = float(os.environ.get('ONB_DATA_CHECK_MIN_HOURS') or 6)
DATA_MAX_QUEUED_PER_CYCLE = int(os.environ.get('ONB_DATA_CHECK_MAX_PER_CYCLE') or 2)


def atera_data_auto_queue(g, dry_run=False, force_hours=False):
    """Queue the browser check sparingly (it costs a runner browser run): at most every 6 hours (ONB_DATA_CHECK_MIN_HOURS; inside Mon-Fri 09-17 ET that is at most 2 runs a business day)
    per ACTIVE client that is not finished (a Done step is never re-queued automatically; the button still works)
    (not archived, auto-run on, Atera linked, nc-3.handoff done = the IT document is filed so passwords are being entered, nc-3.data not done / N/A / failed /
    already queued), only in business hours (Mon-Fri 09-17 America/New_York), and at most ONB_DATA_CHECK_MAX_PER_CYCLE (2) clients per watcher round so a batch never
    floods the runner. The 'Check Atera data now' button in the guide is not limited by any of this."""
    out = []
    if not (force_hours or _data_in_business_hours()): return out
    insts = {x['OnbInstanceId']: x for x in g.items('instances')}
    allrows = {}
    for r in g.items('steps'): allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
    allrows = drop_cynet_rows(g, allrows)
    cand = []
    for k, i in insts.items():
        if i.get('Archived') or i.get('Track') != 'new-client' or not auto_run_enabled(i) or not atera_linked(i): continue
        rows = allrows.get(k, {}); s = rows.get(DATA_CHECK_STEP)
        if not s or (s.get('Status') or 'todo') in ('done', 'skipped', 'needs_input') or (s.get('BotQueue') or '') in ('queued', 'running', 'paused'): continue
        if not status_complete('nc-3.handoff', row=rows.get('nc-3.handoff')) or 'nc-3.handoff' not in rows: continue
        obj = parse_detail_obj(s)
        stamps = [(obj.get('data_check') or {}).get('checked_at'), obj.get('auto_queued_at'), (obj.get('check_request') or {}).get('at'), (obj.get('data_check') or {}).get('last_error_at')]
        last = max([t for t in (parse_iso_dt(x or '') for x in stamps) if t], default=None)
        gap = max(DATA_MIN_GAP_HOURS, 24) if (s.get('BotQueue') or '') == 'failed' else DATA_MIN_GAP_HOURS   # a failed run (e.g. Atera signed out) is retried only after a day
        if last and now_dt() - last < datetime.timedelta(hours=gap): continue
        cand.append((last or datetime.datetime(2000, 1, 1, tzinfo=datetime.timezone.utc), k))
    for _t, k in sorted(cand)[:DATA_MAX_QUEUED_PER_CYCLE]:
        out.append({'instance': k, 'name': insts[k].get('Title'), 'outcome': 'would_queue' if dry_run else 'queued'})
        if dry_run: continue
        def mut(o, c): o['auto_queued_at'] = now(); return {'BotQueue': 'queued', 'UpdatedByName': WHO, 'UpdatedAtIso': now()}
        _data_write(g, k, mut, 'Atera data check auto-queued (recurring, business hours, at most every 6 h)')
    return out


def atera_data_apply_cmd(g, iid, found=None, fail=None, dry_run=False, attachments=None):
    """After the RUNNER read the customer's Passwords tab in the browser: tick the matching password items and finish the check.
    found = list of {"name": <Name column>, "username": <Username column>} (a {"entries": [...]} wrapper is accepted). ANY other key (password, pass, secret, ...) is DISCARDED
    unread and counted, never stored or printed. Matching is a keyword map on name + username (see DATA_PW_RULES); only items still open are ticked, never unticked, and an N/A
    item stays N/A. Writes Detail.data_check (counts and item ids only), Status partial/done from the checklist, queue completed.
    --fail "reason" (e.g. Atera browser sign-in needed): nothing is ticked; queue 'failed' with the reason, status unchanged, so the button retries it at once; the automatic schedule retries a failed check after 24 h."""
    i = instance(g, iid); s = step(g, iid, DATA_CHECK_STEP)
    items = atera_data_def(g, i, s); ids = {it['id'] for it in items}
    if fail is not None:
        if not dry_run:
            def mut(o, c):
                o['data_check'] = dict(o.get('data_check') or {}, last_error=fail[:200], last_error_at=now()); return {'BotQueue': 'failed', 'BotResult': 'Atera data check did not run: ' + fail[:200], 'UpdatedByName': WHO, 'UpdatedAtIso': now()}
            _data_write(g, iid, mut, 'Atera data check failed: ' + fail[:160])
        return {'ok': False, 'instance': iid, 'failed': fail[:200]}
    if attachments is not None and (isinstance(attachments, bool) or not isinstance(attachments, int) or attachments < 0):
        return {'ok': False, 'instance': iid, 'reason': '--attachments must be a whole number of files (0 or more)'}
    if found is None and attachments is None: found = []
    raw = found; pw_read = found is not None
    if isinstance(raw, dict): raw = raw.get('entries', [])
    if pw_read and not isinstance(raw, list): return {'ok': False, 'instance': iid, 'reason': '--found must be a JSON list of {"name","username"} objects'}
    entries, dropped = [], set()
    for e in (raw if pw_read else []):
        if not isinstance(e, dict): continue
        for key in e:
            if key not in ('name', 'title', 'username', 'user', 'login'): dropped.add(str(key)[:20])
        entries.append((str(e.get('name') or e.get('title') or '')[:200], str(e.get('username') or e.get('user') or e.get('login') or '')[:200]))
    matched = {}
    for nm, un in entries:
        for item in data_match_entry(nm, un):
            if item in ids: matched[item] = matched.get(item, 0) + 1
    unmatched = sum(1 for nm, un in entries if not [x for x in data_match_entry(nm, un) if x in ids])
    att_tick = attachments is not None and attachments >= 1 and 'attachments' in ids
    state0 = checklist_state_map(s)
    newly = [it for it in matched if state0.get(it) not in ('done', 'skipped')]
    if att_tick and state0.get('attachments') not in ('done', 'skipped'): newly.append('attachments')
    res = {'ok': True, 'instance': iid, 'entries_seen': len(entries) if pw_read else None, 'matched_items': sorted(matched), 'newly_ticked': sorted(newly), 'unmatched_entries': unmatched,
           'discarded_keys': sorted(dropped), 'dry_run': dry_run}
    if attachments is not None: res['attachments_count'] = attachments
    if dropped: res['warning'] = 'extra keys were supplied and discarded unread (never pass password values); call with only name and username'
    if dry_run: return res
    final = {}
    def mut(o, c):
        ck = dict(o.get('checklist') or {})
        for it in matched:
            if ck.get(it) not in ('done', 'skipped'): ck[it] = 'done'
        if att_tick and ck.get('attachments') not in ('done', 'skipped'): ck['attachments'] = 'done'
        o['checklist'] = ck
        dc = dict(o.get('data_check') or {}); dc.pop('last_error', None); dc.pop('last_error_at', None)
        if pw_read: dc.update(passwords={'entries_seen': len(entries), 'matched': matched, 'unmatched': unmatched}, source='Atera Passwords tab (names and usernames only) and Attachments tab (count only)')
        if attachments is not None: dc['attachments'] = {'count': attachments, 'checked_at': now()}
        dc.update(checked_at=now(), by=WHO)
        o['data_check'] = dc; o.pop('check_request', None)
        p = {'BotQueue': 'completed', 'UpdatedByName': WHO, 'UpdatedAtIso': now()}
        new = data_apply_status(p, c, items, ck); final['status'] = new or (c.get('Status') or 'todo'); final['result'] = p.get('BotResult'); return p
    _data_write(g, iid, mut, f"Atera data check: {str(len(entries)) + ' Passwords entries seen' if pw_read else 'Passwords tab not read'}{', Attachments tab ' + str(attachments) + ' file(s)' if attachments is not None else ''}, {len(newly)} item(s) ticked ({', '.join(sorted(newly)) or 'none'}); status {final.get('status')}")
    res.update(status=final.get('status'), result=final.get('result')); return res



# ---------------------------------------------------------------------------------------------------------------------------------------
# atera-verify (Allen, Dec 16 2026 5:10 PM ET: "we need this onboarding tool to answer it's own questions. Look in the tool go to atera and
# verify if that information is there"; 5:11 PM: every checklist item and step in every section that can be verified in Atera; 5:12 PM: be
# efficient, group checks that are in the same place in Atera).
# Reads each Atera place ONCE per run and reuses it for every client and every item:
#   customers list (1 paged read)  -> nc-1.3 customer exists
#   contacts list (1 paged read)  -> nc-3.data / contacts
#   agents list (1 paged read)    -> nc-4.2 agent check-in, nc-4.1 deploy-atera
#   tickets list (1 paged read)   -> nc-3.handoff hint only (IT Information Document tickets); never marks
#   knowledgebases (1 paged read) -> nc-4.access, nc-4.network/isp-bill-confirm, nc-4.docs/concerns-*, nc-4.inventory, nc-4.12 (never marks nc-4.access or nc-4.docs done)
#   browser file (optional)       -> nc-3.data attachments + pw-* from ONE visit per client page reading both the Passwords and Attachments tabs
# Never waits on nc-3.handoff. Only ticks / marks; never unticks, never reopens, never changes N/A, needs_input or in_progress steps.
# Never touches Cynet. Read-only in Atera. No e-mail. Does not use or write the contacts cache.
# ---------------------------------------------------------------------------------------------------------------------------------------
VERIFY_NOTE = 'Verified in Atera by Grokbot'
VERIFY_BROWSER_MAX_AGE_H = 48

def _atera_paged_all(path):
    a = atera(); out = []; pg = 1
    while True:
        d = _atera_get_retry(a, f'{path}{"&" if "?" in path else "?"}page={pg}&itemsInPage=50')
        if isinstance(d, list): return d
        out += d.get('items') or []
        if pg >= int(d.get('totalPages') or 1): return out
        pg += 1


# --- Atera Knowledge Base helpers (read-only, non-secret evidence extraction) ---
_KB_PLACEHOLDER_RE = re.compile(
    r'^(?:to confirm|tbd|unknown|none|n/?a|not recorded|pending|missing|\(not in [^)]*\)|-+|\?+)$',
    re.I,
)
_KB_BOILERPLATE_RE = re.compile(
    r'(?i)(?:'
    r'^internal client overview compiled\b|'
    r'do not paste password or pin values|'
    r'passwords,\s*wi-?fi keys,\s*pins,?\s*and otp seeds are stored in the customer passwords tab|'
    r'copy account numbers or ips from the lexful source during entry|'
    r'^(?:operational|network|identity and email) documentation from lexful\.|'
    r'^credentials stay in the passwords tab\.|'
    r'^wi-?fi pre-shared keys are in the passwords tab|'
    r'^from halo tickets,\s*\w+\s+\d+,\s*\d{4}|'
    r'^numbers in brackets are halo ticket numbers\.|'
    r'do not hand-key these as atera agents'
    r')'
)
_KB_CRED_LINE_RE = re.compile(r'(?i)\b(?:password|passwd|passcode|pin|otp\s*seed|recovery\s*key|secret)\s*[:=]')

def _kb_norm(s):
    s = (s or '').lower().replace('&', ' and ').replace('\u2019', "'").replace('\u2018', "'")
    return re.sub(r'[^a-z0-9]+', ' ', s).strip()

def _kb_is_placeholder(val):
    v = re.sub(r'\s+', ' ', (val or '')).strip()
    return not v or bool(_KB_PLACEHOLDER_RE.match(v))

def _kb_plain_lines(ctx):
    import html as _html
    t = re.sub(r'<(?:br|p|div|li|tr|h[1-6])\b[^>]*>', '\n', ctx or '', flags=re.I)
    t = re.sub(r'<t[hd]\b[^>]*>', ' | ', t, flags=re.I)
    t = _html.unescape(re.sub(r'<[^>]+>', '', t))
    out = []
    for raw in t.splitlines():
        ln = re.sub(r'\s+', ' ', raw).strip()
        if not ln: continue
        if _KB_CRED_LINE_RE.search(ln): continue
        if _KB_BOILERPLATE_RE.search(ln): continue
        out.append(ln)
    return out

def _kb_strip_prefix(title):
    t = re.sub(r'^.*?\s[\u2013\u2014-]\s+', '', title or '').strip()
    return t or (title or '').strip()

def _kb_parse_article(kb):
    title = str(kb.get('KBProduct') or '').strip()
    suffix = _kb_strip_prefix(title)
    lines = _kb_plain_lines(kb.get('KBContext') or '')
    kv = {}
    sections = {'': []}
    cur_sec = ''
    known_heads = {
        "who's who summary", "who\u2019s who summary", "directory note",
        "locations (from lexful)", "people and pcs", "who to contact",
        "counts by type", "backup", "remote access", "virtualization",
        "voice / pbx", "vendors", "internet / wan", "lan",
        "wireless (names only)", "printing", "active directory / entra",
        "email", "device encryption", "applications", "sharepoint / libraries",
        "file shares", "domains", "documents", "microsoft tenant",
        "security (policy summary, no secrets)", "open item", "licenses",
    }
    for ln in lines:
        hm = re.match(r'^#{1,4}\s+(.+)$', ln)
        if hm:
            cur_sec = hm.group(1).strip().lower()
            sections.setdefault(cur_sec, [])
            continue
        if ln.lower().rstrip(':') in known_heads:
            cur_sec = ln.lower().rstrip(':')
            sections.setdefault(cur_sec, [])
            continue
        sections.setdefault(cur_sec, []).append(ln)
        if ln.startswith('|') and ln.count('|') >= 2:
            parts = [p.strip() for p in ln.strip('|').split('|')]
            if len(parts) >= 2:
                k0, v0 = parts[0].strip(), parts[1].strip()
                if k0.lower() not in ('field', 'item', 'person', 'ticket', '') and not (k0.lower() == 'address' and v0.lower() == 'purpose') and not set(k0) <= set(':- '):
                    if not _kb_is_placeholder(v0):
                        kv.setdefault(k0.lower(), v0)
        elif ':' in ln and not ln.startswith('*') and not ln.startswith('-'):
            k0, v0 = ln.split(':', 1)
            k0, v0 = k0.strip(), v0.strip()
            if 1 <= len(k0) <= 65 and not _kb_is_placeholder(v0):
                kv.setdefault(k0.lower(), v0)
    return {
        'id': kb.get('KBID'),
        'title': title,
        'suffix': suffix,
        'suffix_low': suffix.lower(),
        'lines': lines,
        'text': '\n'.join(lines),
        'low': '\n'.join(lines).lower(),
        'kv': kv,
        'sections': sections,
    }

def _kb_group_by_client(kbs):
    if kbs is None: return None
    by = {}
    for kb in kbs:
        if not isinstance(kb, dict): continue
        lines = _kb_plain_lines(kb.get('KBContext') or '')
        if not lines: continue
        cat = _kb_norm(kb.get('CategoryName'))
        sec = _kb_norm(kb.get('SectionName'))
        keys = set()
        if cat: keys.add(cat)
        if cat == 'clients' and sec: keys.add(sec)
        if sec.startswith('documentation '):
            tail = sec[len('documentation '):].strip()
            if tail: keys.add(tail)
        for key in keys:
            by.setdefault(key, []).append(kb)
    return by

def _kb_articles_for_client(kb_by, inst_title, cust_name=None):
    if kb_by is None: return None
    seen = set(); out = []
    for nm in (inst_title, cust_name):
        nk = _kb_norm(nm)
        if not nk: continue
        for kb in kb_by.get(nk, []):
            kid = kb.get('KBID') or kb.get('KBProduct')
            if kid in seen: continue
            seen.add(kid)
            out.append(_kb_parse_article(kb))
    return out

def _kb_kv_get(art, *prefixes):
    for p in prefixes:
        p = p.lower()
        for k, v in art['kv'].items():
            if k == p or k.startswith(p):
                if not _kb_is_placeholder(v):
                    return v
    return None

def _kb_sec_lines(art, *names):
    for n in names:
        n = n.lower()
        for k, arr in art['sections'].items():
            if k == n or n in k:
                clean = [x for x in arr if not _kb_is_placeholder(x) and not re.match(r'^\|?\s*:?-{2,}', x)]
                if clean: return clean
    return []

def _kb_eval_client(articles, agents=None):
    """Evaluate checklist items and steps verifiable from Atera KB articles.
    Returns dict: {'nc-4.access': {item: evidence}, 'nc-4.network': {item: evidence},
                   'nc-4.docs': {item: evidence}, 'steps': {'nc-4.inventory': (ok, ev), 'nc-4.12': (ok, ev)}}."""
    res = {'nc-4.access': {}, 'nc-4.network': {}, 'nc-4.docs': {}, 'steps': {}}
    if not articles:
        return res

    by_role = {k: [] for k in ('overview', 'env', 'network', 'backup_sec', 'identity', 'apps', 'inventory', 'docs_index', 'halo_open', 'domains')}
    for a in articles:
        sl = a['suffix_low']
        if 'client overview' in sl: by_role['overview'].append(a)
        elif 'environment' in sl: by_role['env'].append(a)
        elif sl.startswith('network') or 'network (wan' in sl: by_role['network'].append(a)
        elif 'backup, security' in sl: by_role['backup_sec'].append(a)
        elif 'identity, microsoft' in sl: by_role['identity'].append(a)
        elif 'applications, sharepoint' in sl: by_role['apps'].append(a)
        elif 'device inventory' in sl: by_role['inventory'].append(a)
        elif 'documents and file index' in sl: by_role['docs_index'].append(a)
        elif 'tickets still open' in sl: by_role['halo_open'].append(a)
        elif sl == 'domains': by_role['domains'].append(a)

    ov = by_role['overview'][0] if by_role['overview'] else None
    env = by_role['env'][0] if by_role['env'] else None
    net = by_role['network'][0] if by_role['network'] else None
    bsec = by_role['backup_sec'][0] if by_role['backup_sec'] else None
    ident = by_role['identity'][0] if by_role['identity'] else None
    apps = by_role['apps'][0] if by_role['apps'] else None
    inv = by_role['inventory'][0] if by_role['inventory'] else None
    didx = by_role['docs_index'][0] if by_role['docs_index'] else None
    halo = by_role['halo_open'][0] if by_role['halo_open'] else None

    ac = res['nc-4.access']

    # --- nc-4.access: Post-access readout ---
    # 1. readout-firewall: specific firewall platform/vendor documented in env/backup_sec/network
    FW_VENDORS = r'\b(meraki|sonicwall|fortigate|fortinet|unifi|ubiquiti|watchguard|pfsense|sophos|cato|palo alto|cisco asa|firepower|udm|usg)\b'
    for src in [x for x in (env, bsec, net) if x]:
        fw_val = _kb_kv_get(src, 'firewall', 'web filter', 'platform', 'network')
        if fw_val and re.search(FW_VENDORS, fw_val, re.I):
            m = re.search(FW_VENDORS, fw_val, re.I)
            ac['readout-firewall'] = f'KB "{src["suffix"]}": {m.group(1)} firewall/network security documented'
            break

    # 2. readout-mfa: MFA/2FA platform or status explicitly documented
    MFA_PAT = r'\b(duo|mfa|2fa|multi[- ]factor|two[- ]factor|authenticator)\b'
    for src in articles:
        if src in by_role['halo_open']: continue
        if 'duo' in src['suffix_low'] or 'mfa' in src['suffix_low'] or '2fa' in src['suffix_low']:
            ac['readout-mfa'] = f'KB "{src["suffix"]}": MFA/2FA configuration documented'
            break
        if src in (env, bsec, ident):
            sec_val = _kb_kv_get(src, 'security', 'mfa', '2fa')
            if sec_val and re.search(MFA_PAT, sec_val, re.I):
                ac['readout-mfa'] = f'KB "{src["suffix"]}": MFA/2FA documented'
                break

    # 3. readout-licenses: explicit license counts/plans documented
    LIC_PAT = r'(?:\b(?:\d+|one|two|three|four|five|six|seven|eight|nine|ten)\s+(?:mvp lite\s+)?(?:seats?|licenses?)\b|\bmvp lite\b)'
    for src in articles:
        if src in by_role['halo_open']: continue
        if 'licens' in src['suffix_low']:
            ac['readout-licenses'] = f'KB "{src["suffix"]}": licensing details documented'
            break
        if re.search(LIC_PAT, src['low']):
            ac['readout-licenses'] = f'KB "{src["suffix"]}": seat/license count documented'
            break

    # 4. readout-backup: substantive backup platform documented (never an open "Confirm backup" question)
    BK_VENDORS = r'\b(axcient|dropsuite|datto|veeam|acronis|backblaze|carbonite|bdr|cove|skykick|spanning)\b'
    if bsec:
        bk_lines = _kb_sec_lines(bsec, 'backup')
        if bk_lines and any(re.search(BK_VENDORS, ln, re.I) for ln in bk_lines):
            ac['readout-backup'] = f'KB "{bsec["suffix"]}": backup platform documented'
    if 'readout-backup' not in ac and env:
        bk_val = _kb_kv_get(env, 'backup', 'security and backup')
        if bk_val and re.search(BK_VENDORS, bk_val, re.I):
            ac['readout-backup'] = f'KB "{env["suffix"]}": backup platform documented'

    # --- nc-4.access: Intake questionnaire ---
    # 5. intake-business: non-placeholder Business type + at least one other business detail
    if ov:
        btype = _kb_kv_get(ov, 'business type')
        other = any(_kb_kv_get(ov, f) for f in ('address', 'phone', 'main contact', 'key contacts', 'billing email'))
        if btype and other:
            ac['intake-business'] = f'KB "{ov["suffix"]}": business type ({btype[:40]}) and contact/address documented'

    # 6. intake-locations: location/office + headcount/user count or staff list
    loc_src = None; hc_src = None
    if ov and (_kb_kv_get(ov, 'address') or _kb_sec_lines(ov, 'locations')):
        loc_src = ov['suffix']
    elif env and _kb_kv_get(env, 'offices', 'office', 'server location'):
        loc_src = env['suffix']
    if ov:
        ww = ' '.join(_kb_sec_lines(ov, "who's who", "who\u2019s who"))
        if re.search(r'\b(?:\d+|one|two|three|four|five|six|seven|eight|nine|ten|dozen)\s+(?:managed\s+)?(?:users?|seats?|employees?|staff|workstations?|laptops?|pcs?|people)\b', ww, re.I):
            hc_src = ov['suffix']
    if not hc_src and env and (_kb_sec_lines(env, 'people and pcs', 'who to contact') or re.search(r'\b(?:\d+|two|three|four|five)\s+(?:users?|staff|employees?)\b', env['low'])):
        hc_src = env['suffix']
    if not hc_src and inv and _kb_sec_lines(inv, 'counts by type'):
        hc_src = inv['suffix']
    if loc_src and hc_src:
        cites = loc_src if loc_src == hc_src else f'{loc_src}, {hc_src}'
        ac['intake-locations'] = f'KB "{cites}": location and user/device headcount documented'

    # 7. intake-hipaa: explicit compliance requirements/status documented
    for src in articles:
        if re.search(r'\b(hipaa|pci[- ]dss|\bpci\b|finra|ferpa|soc\s*2)\b', src['low']):
            m = re.search(r'\b(hipaa|pci[- ]dss|\bpci\b|finra|ferpa|soc\s*2)\b', src['text'], re.I)
            ac['intake-hipaa'] = f'KB "{src["suffix"]}": {m.group(1)} compliance noted'
            break

    # 8. intake-it: current IT arrangement (substantive Who's Who summary or Environment IT arrangement)
    if ov:
        ww = ' '.join(_kb_sec_lines(ov, "who's who", "who\u2019s who"))
        if len(ww) >= 25 and not _kb_is_placeholder(ww):
            ac['intake-it'] = f'KB "{ov["suffix"]}": current IT/support arrangement documented in Who\'s Who summary'
    if 'intake-it' not in ac and env:
        if any(_kb_kv_get(env, f) for f in ('billing to alpha cis', 'virtual employee', 'service', 'tenant', 'identity and devices')):
            ac['intake-it'] = f'KB "{env["suffix"]}": current IT environment documented'

    # 9. intake-vendors: LOB vendor contacts / software vendors
    if bsec and _kb_sec_lines(bsec, 'vendors'):
        ac['intake-vendors'] = f'KB "{bsec["suffix"]}": Vendors section documented'
    elif env and any(_kb_kv_get(env, f) for f in ('practice software', 'tax and client software', 'job software', 'estimating', 'carrier support', 'website and domain', 'copier')):
        ac['intake-vendors'] = f'KB "{env["suffix"]}": line-of-business software/vendors documented'
    elif apps and _kb_sec_lines(apps, 'applications'):
        ac['intake-vendors'] = f'KB "{apps["suffix"]}": line-of-business applications documented'

    # 10. intake-faxvideo: VoIP / phones / fax / video conferencing
    VOIP_PAT = r'\b(teamstel|teams phone|direct routing|cytracom|ringcentral|8x8|nextiva|vonage|voip|pbx|zoom|dial[- ]in|fax)\b'
    if env:
        pv = _kb_kv_get(env, 'phones', 'voip', 'voice', 'video', 'fax')
        if pv and not _kb_is_placeholder(pv):
            ac['intake-faxvideo'] = f'KB "{env["suffix"]}": phone/VoIP setup documented'
    if 'intake-faxvideo' not in ac and bsec:
        vl = _kb_sec_lines(bsec, 'voice / pbx')
        if vl and any(re.search(VOIP_PAT, ln, re.I) for ln in vl):
            ac['intake-faxvideo'] = f'KB "{bsec["suffix"]}": Voice/PBX documented'
    if 'intake-faxvideo' not in ac:
        for src in articles:
            if src in by_role['halo_open']: continue
            if re.search(r'\b(cytracom|teamstel|teams phone|voip|ringcentral|8x8|nextiva|dial-in number for teams)\b', src['suffix_low']):
                ac['intake-faxvideo'] = f'KB "{src["suffix"]}": phone/video conferencing documented'
                break

    # 11. intake-bills: ISP or phone bills explicitly on file
    for src in articles:
        if re.search(r'\b(?:isp|internet|phone|telecom|comcast|at&t|spectrum|verizon)\s+(?:bill|invoice|statement)\b', src['low']):
            ac['intake-bills'] = f'KB "{src["suffix"]}": ISP/phone bill referenced'
            break

    # 12. intake-remote: non-placeholder Remote control preferences or documented VPN/RDS/remote access method
    if ov and _kb_kv_get(ov, 'remote control preferences'):
        ac['intake-remote'] = f'KB "{ov["suffix"]}": remote control preferences documented'
    elif env:
        if any(_kb_kv_get(env, f) for f in ('old firm access', 'web filter and vpn', 'svr-rds', 'remote access', 'vpn')) or re.search(r'\b(remote desktop|netextender|vpn|splashtop|screenconnect|teamviewer|citrix|cato)\b', env['low']):
            ac['intake-remote'] = f'KB "{env["suffix"]}": remote access method documented'

    # 13. intake-byod: explicit BYOD / device policy documented
    for src in articles:
        if re.search(r'\b(byod|bring your own device|personal device policy|mobile device policy|acceptable use policy)\b', src['low']):
            ac['intake-byod'] = f'KB "{src["suffix"]}": BYOD/device policy documented'
            break

    # 14. intake-ticketing: existing documentation index or Halo ticketing summary in KB
    if didx or halo:
        cites = ', '.join(x['suffix'] for x in (didx, halo) if x)
        ac['intake-ticketing'] = f'KB "{cites}": existing documentation/ticketing records in Atera KB'

    # --- nc-4.network: isp-bill-confirm ---
    # Requires BOTH ISP connection type (Fiber/Cable/Ethernet/DSL) AND static IP / CIDR confirmation (not Lexful boilerplate)
    ISP_CONN_RE = r'\b(fiber|cable|ethernet|dsl|coax|broadband)\b'
    STATIC_IP_RE = r'\b(?:static\s+ips?|/\d{2}\s+block|ip\s+block)\b'
    has_conn = None; has_static = None
    for src in [x for x in (net, env) if x]:
        if not has_conn and re.search(ISP_CONN_RE, src['low']): has_conn = src['suffix']
        if not has_static and re.search(STATIC_IP_RE, src['low']): has_static = src['suffix']
    if has_conn and has_static:
        cites = has_conn if has_conn == has_static else f'{has_conn}, {has_static}'
        res['nc-4.network']['isp-bill-confirm'] = f'KB "{cites}": ISP connection type and static IP details documented'

    # --- nc-4.inventory (step without checklist): all 3 pillars required ---
    has_inv = bool(inv and _kb_sec_lines(inv, 'counts by type')) or bool(env and (agents or 0) >= 1 and (_kb_sec_lines(env, 'people and pcs') or re.search(r'\b(svr-|server|workstation|laptop|pc)\b', env['low'])))
    has_apps = bool(apps) or bool(env and any(_kb_kv_get(env, f) for f in ('sharepoint', 'files', 'email and files', 'practice software', 'job software', 'estimating', 'tax and client')))
    has_bk = 'readout-backup' in ac
    has_sec = bool(bsec and _kb_sec_lines(bsec, 'security')) or bool(env and any(_kb_kv_get(env, f) for f in ('security', 'email filter', 'email filters', 'security and backup')))
    if has_inv and has_apps and has_bk and has_sec:
        cites = ', '.join(dict.fromkeys(x['suffix'] for x in (inv, apps, bsec, env) if x))
        res['steps']['nc-4.inventory'] = (True, f'KB ({cites}): inventory, apps/storage, backup and security documented')
    else:
        missing = [nm for nm, ok in (('inventory', has_inv), ('apps/storage', has_apps), ('backup', has_bk), ('security', has_sec)) if not ok]
        res['steps']['nc-4.inventory'] = (False, 'KB missing: ' + ', '.join(missing))

    # --- nc-4.12 Physical layer (step without checklist): >= 2 physical categories documented ---
    phys_cats = set(); phys_cites = []
    for src in articles:
        hits = set()
        if re.search(r'\b(server rack|back of rack|hyland rack|server room|network closet|server closet|\bmdf\b|\bidf\b)\b', src['low']):
            hits.add('rack/closet')
        if re.search(r'\b(patch panel|cabling|cable label)\b', src['low']):
            hits.add('patch-panel/cabling')
        if re.search(r'\b(battery backup|\bups\b)\b', src['low']):
            hits.add('UPS/battery-backup')
        if hits:
            phys_cats |= hits
            if src['suffix'] not in phys_cites: phys_cites.append(src['suffix'])
    if len(phys_cats) >= 2:
        res['steps']['nc-4.12'] = (True, f'KB "{", ".join(phys_cites[:2])}": physical layer documented ({", ".join(sorted(phys_cats))})')
    else:
        res['steps']['nc-4.12'] = (False, 'physical layer (closet/rack, cabling, UPS) not sufficiently documented in KB')

    # --- nc-4.docs: Immediate Concerns & Recommendations checklist (NEVER marks nc-4.docs step done; human tech review required) ---
    dc = res['nc-4.docs']
    # concerns-gaps: documented open security/infrastructure gaps
    gap_cites = []
    for src in articles:
        if re.search(r'^(?:confirm\s+|phishing\s+with\s+)', src['suffix_low']):
            gap_cites.append(src['suffix'])
        elif src in by_role['halo_open'] and re.search(r'\b(backup|security|global administrator|break-glass|site visit|avanan|offline|drops|phishing)\b', src['low']):
            gap_cites.append(src['suffix'])
        elif src in by_role['identity'] and 'no recovery key' in src['low']:
            gap_cites.append(src['suffix'])
        elif src in by_role['env'] and re.search(r'\b(confirm this|confirm who holds)\b', src['low']):
            gap_cites.append(src['suffix'])
    if gap_cites:
        dc['concerns-gaps'] = f'KB "{", ".join(list(dict.fromkeys(gap_cites))[:2])}": open security/infrastructure gap(s) documented'

    # concerns-performance: documented performance/slowness/freeze issues
    for src in articles:
        if re.search(r'\b(pc is slow|programs freeze|performance|high cpu|latency|jitter|bottleneck|sluggish)\b', src['suffix_low']) or (src in by_role['halo_open'] and re.search(r'\b(slow|freeze|latency|jitter|performance)\b', src['low'])):
            dc['concerns-performance'] = f'KB "{src["suffix"]}": performance issue documented'
            break

    # concerns-eol: documented EOL / outdated / replacement hardware or OS
    for src in articles:
        if re.search(r'\b(end of life|end-of-life|\beol\b|windows 7|server 2012|server 2016|unsupported hardware)\b', src['low']):
            dc['concerns-eol'] = f'KB "{src["suffix"]}": EOL/aging hardware or OS documented'
            break

    # concerns-next: documented next steps / items needing decision or follow-up
    next_cites = []
    if halo and re.search(r'\b(need a decision|needs action|should be confirmed|ones that matter|check these before closing|needs scheduling|needs onsite|follow up|waiting on)\b', halo['low']):
        next_cites.append(halo['suffix'])
    for src in articles:
        if src is not halo and (re.search(r'^confirm\s+', src['suffix_low']) or _kb_sec_lines(src, 'open item')):
            next_cites.append(src['suffix'])
    if next_cites:
        dc['concerns-next'] = f'KB "{", ".join(list(dict.fromkeys(next_cites))[:2])}": open next steps / follow-up items documented'

    return res


def _verify_step_write(g, iid, sid, want, note_lines, allow_done=False, what=None):
    """Merge-safe checklist tick for any step (nc-4.access, nc-4.network, nc-4.docs).
    Only ticks items not already done/skipped. Moves todo -> partial (or done only if allow_done and all satisfied).
    Never unticks, never reopens done, never changes skipped / needs_input / in_progress status."""
    def go():
        c = step(g, iid, sid)
        cur = (c.get('Status') or 'todo').strip()
        if cur == 'skipped': return c
        obj = parse_detail_obj(c)
        ck = dict(obj.get('checklist') or {})
        added = []
        for it in want:
            if ck.get(it) not in ('done', 'skipped'):
                ck[it] = 'done'; added.append(it)
        if not added: return c
        obj['checklist'] = ck
        av = dict(obj.get('atera_verify') or {})
        av['checked_at'] = now()
        av['ticked'] = sorted(set(av.get('ticked') or []) | set(added))
        ev_map = dict(av.get('kb_evidence') or {})
        for it in added: ev_map[it] = want[it]
        av['kb_evidence'] = ev_map
        obj['atera_verify'] = av
        patch = {'Detail': json.dumps(obj, ensure_ascii=False), 'UpdatedByName': WHO, 'UpdatedAtIso': now()}
        if cur in ('todo', ''):
            new_st = 'partial'
            if allow_done:
                inst = next((x for x in g.items('instances', f"OnbInstanceId eq '{iid}'") if x.get('OnbInstanceId') == iid), None)
                items = checklist_def(detail(catalog(), (inst or {}).get('Track') or 'new-client', c, legacy_catalog()), c, inst)
                if items and all(ck.get(x['id']) in ('done', 'skipped') for x in items):
                    new_st = 'done'
            patch.update(Status=new_st, StatusBy=WHO, StatusAtIso=now())
        if note_lines:
            note_txt = '\n'.join(note_lines)
            patch['Notes'] = ((c.get('Notes') or '') + '\n' + f'[{now()} {WHO}] {note_txt}').strip()
        g.update('steps', c, patch); return c
    r = with_retry(go)
    if what: event(g, iid, sid, what)
    return r


def atera_verify_snapshot(fetch=None):
    """One read per Atera place. Returns grouped lookups; a failed read is recorded and its checks are skipped (never guessed)."""
    fetch = fetch or _atera_paged_all
    snap = {'reads': {}, 'errors': {}}
    for key, path in (('customers', '/customers'), ('contacts', '/contacts'), ('agents', '/agents'), ('tickets', '/tickets'), ('knowledgebases', '/knowledgebases')):
        try:
            rows = fetch(path); snap['reads'][key] = len(rows)
        except (Exception, SystemExit) as e:
            rows = None; snap['errors'][key] = str(e)[:120]
        snap[key] = rows
    snap['cust'] = None if snap['customers'] is None else {str(c.get('CustomerID')): c for c in snap['customers']}
    def group(rows, keep=lambda x: True):
        if rows is None: return None
        by = {}
        for x in rows:
            if keep(x): by.setdefault(str(x.get('CustomerID')), []).append(x)
        return by
    snap['contacts_by'] = group(snap['contacts'], lambda x: not x.get('Archived'))
    snap['agents_by'] = group(snap['agents'])
    snap['tickets_by'] = group(snap['tickets'])
    snap['kb_by'] = _kb_group_by_client(snap['knowledgebases'])
    return snap

def atera_verify_browser(path):
    """{customer_id: {'passwords': [{'name','username'}], 'attachments': n|None}} from a browser pass file (one visit per client page, both tabs).
    Only Name + Username of password entries are kept; any other key is discarded unread. Returns (by, info)."""
    if not path: return {}, {'browser_file': None}
    p = pathlib.Path(path)
    if not p.exists(): return {}, {'browser_file': str(p), 'error': 'not found'}
    raw = json.loads(p.read_text() or 'null')
    if isinstance(raw, dict): raw = raw.get('clients') or raw.get('results') or []
    by = {}; dropped = set()
    for x in raw if isinstance(raw, list) else []:
        if not isinstance(x, dict) or x.get('signed_out'): continue
        cid = str(x.get('atera_customer_id') or x.get('cid') or '')
        if not cid: continue
        pw = x.get('passwords', x.get('found'))
        entries = None
        if isinstance(pw, list):
            entries = []
            for e in pw:
                if not isinstance(e, dict): continue
                dropped |= {str(k)[:20] for k in e if k not in ('name', 'title', 'username', 'user', 'login')}
                entries.append((str(e.get('name') or e.get('title') or '')[:200], str(e.get('username') or e.get('user') or e.get('login') or '')[:200]))
        att = x.get('attachments')
        att = att if isinstance(att, int) and not isinstance(att, bool) and att >= 0 else None
        by[cid] = {'passwords': entries, 'attachments': att}
    age_h = (time.time() - p.stat().st_mtime) / 3600
    return by, {'browser_file': str(p), 'clients': len(by), 'age_hours': round(age_h, 1), 'stale': age_h > VERIFY_BROWSER_MAX_AGE_H, 'discarded_keys': sorted(dropped)}

def _v_stamp():
    return datetime.datetime.now().strftime('%b %-d %Y')

def atera_verify(g, iid=None, apply=False, browser_file=None, fetch=None, include_archived=False):
    snap = atera_verify_snapshot(fetch)
    bby, binfo = atera_verify_browser(browser_file)
    insts = [x for x in g.items('instances') if x.get('OnbInstanceId') and not str(x.get('OnbInstanceId')).startswith('_')]
    allrows = {}
    for r in g.items('steps'): allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
    out = {'ok': not snap['errors'], 'apply': apply, 'atera_reads': snap['reads'], 'atera_errors': snap['errors'], 'browser': binfo, 'clients': [], 'marked': []}
    stamp = _v_stamp()
    for i in sorted(insts, key=lambda x: str(x.get('Title') or '')):
        k = i['OnbInstanceId']
        if iid and k != iid: continue
        if (i.get('Archived') and not include_archived) or i.get('Track') != 'new-client': continue
        rows = allrows.get(k, {})
        cid, st = atera_info(i)
        rec = {'instance': k, 'name': i.get('Title'), 'atera_customer_id': cid, 'brand': brand_of(i), 'atera': {}, 'checks': []}
        out['clients'].append(rec)
        if st != 'ready' or not str(cid or '').isdigit():
            rec['skipped'] = 'no Atera customer linked'; continue
        cid = str(cid)
        cust = None if snap['cust'] is None else snap['cust'].get(cid)
        contacts = None if snap['contacts_by'] is None else len(snap['contacts_by'].get(cid, []))
        agents = None if snap['agents_by'] is None else len(snap['agents_by'].get(cid, []))
        expected = expected_machines(i.get('Notes'))
        tks = [] if snap['tickets_by'] is None else snap['tickets_by'].get(cid, [])
        itd = [t.get('TicketID') for t in tks if 'information document' in str(t.get('TicketTitle') or '').lower()]
        kb_arts = _kb_articles_for_client(snap['kb_by'], i.get('Title'), (cust or {}).get('CustomerName'))
        br = bby.get(cid)
        rec['atera'] = {'customer_found': None if snap['cust'] is None else bool(cust), 'customer_name': (cust or {}).get('CustomerName'),
                        'contacts': contacts, 'agents': agents, 'machines_supported': expected, 'it_document_tickets': itd,
                        'kb_articles': (len(kb_arts) if kb_arts is not None else None),
                        'browser_passwords_entries': (len(br['passwords']) if br and br['passwords'] is not None else None),
                        'browser_attachments': (br['attachments'] if br else None)}
        def add(step_id, item, verified, evidence, action=None):
            rec['checks'].append({'step': step_id, 'item': item, 'verified': verified, 'evidence': evidence, 'action': action})

        # nc-1.3 customer exists in Atera
        s = rows.get('nc-1.3')
        if s is not None and cust is not None:
            cur = (s.get('Status') or 'todo').strip()
            act = None
            if cur in ('todo', 'queued', 'in_progress', 'blocked', 'failed', ''):
                act = 'mark done'
                if apply:
                    txt = f'{VERIFY_NOTE} ({stamp}): Atera customer #{cid} "{cust.get("CustomerName")}" exists.'
                    def go(sid='nc-1.3', txt=txt):
                        c = step(g, k, sid)
                        if (c.get('Status') or 'todo').strip() in ('done', 'skipped', 'needs_input'): return
                        g.update('steps', c, {'Status': 'done', 'StatusBy': WHO, 'StatusAtIso': now(), 'BotResult': txt[:60000],
                                              'Notes': ((c.get('Notes') or '') + '\n' + f'[{now()} {WHO}] {txt}').strip(), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
                    with_retry(go); event(g, k, 'nc-1.3', f'status → done ({VERIFY_NOTE}: customer #{cid} exists)')
                out['marked'].append({'instance': k, 'step': 'nc-1.3', 'item': None, 'to': 'done'})
            add('nc-1.3', None, True, f'Atera customer #{cid} exists', act or f'already {cur}')
        elif s is not None:
            add('nc-1.3', None, False, 'customer not found in the Atera customers list' if snap['cust'] is not None else 'Atera customers could not be read')

        # nc-3.data checklist: contacts (API), attachments + pw-* (browser file)
        s = rows.get(DATA_CHECK_STEP)
        if s is not None and (s.get('Status') or 'todo') != 'skipped':
            items = atera_data_def(g, i, s); ids = {it['id'] for it in items}
            state = checklist_state_map(s)
            want = {}
            if contacts is not None and 'contacts' in ids:
                ok = contacts >= 1
                if ok and state.get('contacts') not in ('done', 'skipped'): want['contacts'] = f'Atera has {contacts} contact(s)'
                add(DATA_CHECK_STEP, 'contacts', ok, f'{contacts} Atera contact(s)', 'tick' if 'contacts' in want else ('already ' + state.get('contacts') if ok else None))
            if br and br['attachments'] is not None and 'attachments' in ids:
                ok = br['attachments'] >= 1
                if ok and state.get('attachments') not in ('done', 'skipped'): want['attachments'] = f'{br["attachments"]} file(s) on the Attachments tab'
                add(DATA_CHECK_STEP, 'attachments', ok, f'{br["attachments"]} file(s) on the Attachments tab', 'tick' if 'attachments' in want else ('already ' + state.get('attachments') if ok else None))
            matched = set()
            if br and br['passwords'] is not None:
                for nm, un in br['passwords']:
                    matched |= {m for m in data_match_entry(nm, un) if m in ids}
                for it in sorted(x for x in ids if x.startswith('pw-')):
                    ok = it in matched
                    if ok and state.get(it) not in ('done', 'skipped'): want[it] = 'matching entry on the Passwords tab (name/username only)'
                    add(DATA_CHECK_STEP, it, ok, 'matching Passwords entry' if ok else 'no Passwords entry matched by name', 'tick' if it in want else ('already ' + state.get(it) if ok else None))
            if not br:
                for it in sorted(x for x in ids if x == 'attachments' or x.startswith('pw-')):
                    if state.get(it) not in ('done', 'skipped'):
                        add(DATA_CHECK_STEP, it, None, 'needs the browser (Passwords / Attachments tabs); no browser file given for this client')
            for it in want: out['marked'].append({'instance': k, 'step': DATA_CHECK_STEP, 'item': it, 'to': 'done'})
            if want and apply:
                def mut(o, c, want=dict(want)):
                    ck = dict(o.get('checklist') or {})
                    for it in want:
                        if ck.get(it) not in ('done', 'skipped'): ck[it] = 'done'
                    o['checklist'] = ck
                    av = dict(o.get('atera_verify') or {}); av.update(checked_at=now(), ticked=sorted(set(av.get('ticked') or []) | set(want)))
                    o['atera_verify'] = av
                    p = {'UpdatedByName': WHO, 'UpdatedAtIso': now()}
                    data_apply_status(p, c, items, ck); return p
                _data_write(g, k, mut, f'{VERIFY_NOTE} ({stamp}): ticked ' + ', '.join(sorted(want)))
            elif not want and apply:
                # keep the step status in line with its checklist (partial / done), never reopening
                patch = {}; data_apply_status(patch, s, items, state)
                if patch.get('Status') and patch['Status'] != (s.get('Status') or 'todo'):
                    def mut2(o, c, items=items):
                        p = {'UpdatedByName': WHO, 'UpdatedAtIso': now()}; data_apply_status(p, c, items, dict(o.get('checklist') or {})); return p
                    _data_write(g, k, mut2, 'Atera data: status follows the checklist')

        # nc-4.2 Atera agents checked in
        s = rows.get('nc-4.2')
        if s is not None and agents is not None:
            cur = (s.get('Status') or 'todo').strip()
            if agents >= 1:
                if expected and agents >= expected: new, res = 'done', f'Atera {agents}/{expected}'
                elif expected: new, res = 'partial', f'Atera {agents}/{expected}'
                else: new, res = 'partial', f'Atera {agents} (Machines supported not set)'
                act = None
                if cur in ('todo', '') or (cur == 'partial' and new == 'done'):
                    act = f'mark {new}'
                    if apply:
                        txt = f'{res}. {VERIFY_NOTE} ({stamp}).'
                        def go(new=new, txt=txt):
                            c = step(g, k, 'nc-4.2'); cc = (c.get('Status') or 'todo').strip()
                            if cc in ('done', 'skipped', 'needs_input') or (cc == 'partial' and new != 'done'): return
                            g.update('steps', c, {'Status': new, 'StatusBy': WHO, 'StatusAtIso': now(), 'BotQueue': 'completed', 'BotResult': txt[:60000],
                                                  'Notes': ((c.get('Notes') or '') + '\n' + f'[{now()} {WHO}] {txt}').strip(), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
                        with_retry(go); event(g, k, 'nc-4.2', f'status → {new} ({res}; {VERIFY_NOTE})')
                    out['marked'].append({'instance': k, 'step': 'nc-4.2', 'item': None, 'to': new})
                add('nc-4.2', None, True, res, act or f'already {cur}')
            else:
                add('nc-4.2', None, False, 'Atera shows 0 agents', f'left {cur}')

        # nc-4.1: agents prove the install happened, but the step also needs the instructions to have been sent by hand
        s41 = rows.get('nc-4.1')
        if s41 is not None and agents is not None and agents >= 1 and 'nc-4.1' in rows:
            stt = checklist_state_map(s41)
            if stt.get('deploy-atera') not in ('done', 'skipped'):
                add('nc-4.1', 'deploy-atera', None, f'Atera shows {agents} agent(s), but this item records which deployment path a person used; not ticked automatically')

        # --- Knowledge Base verification (from the single paged /knowledgebases read) ---
        if kb_arts is not None:
            kbev = _kb_eval_client(kb_arts, agents=agents)
            # Checklist-based steps: nc-4.access (manual email step -> partial max), nc-4.network (discovery/survey -> partial max), nc-4.docs (tech review -> partial max)
            for sid in ('nc-4.access', 'nc-4.network', 'nc-4.docs'):
                s = rows.get(sid)
                if s is None or (s.get('Status') or 'todo') == 'skipped': continue
                items = checklist_def(detail(catalog(), i.get('Track'), s, legacy_catalog()), s, i)
                ids = {it['id'] for it in items}
                state = checklist_state_map(s)
                found = kbev.get(sid) or {}
                want = {}
                for it in items:
                    iid_item = it['id']
                    if iid_item in found:
                        ev = found[iid_item]
                        if state.get(iid_item) not in ('done', 'skipped'):
                            want[iid_item] = ev
                        add(sid, iid_item, True, ev, 'tick' if iid_item in want else f'already {state.get(iid_item)}')
                for it in want:
                    out['marked'].append({'instance': k, 'step': sid, 'item': it, 'to': 'done', 'evidence': want[it]})
                if want and apply:
                    notes = [f'{VERIFY_NOTE} ({stamp}, Atera KB): ticked ' + ', '.join(sorted(want))] + [f'  - {it}: {want[it]}' for it in sorted(want)]
                    _verify_step_write(g, k, sid, want, notes, allow_done=False, what=f'{VERIFY_NOTE} ({stamp}, Atera KB): ticked ' + ', '.join(sorted(want)))

            # Whole-step KB checks: nc-4.inventory, nc-4.12
            for sid in ('nc-4.inventory', 'nc-4.12'):
                s = rows.get(sid)
                if s is None or sid not in kbev['steps']: continue
                ok, ev = kbev['steps'][sid]
                cur = (s.get('Status') or 'todo').strip()
                if ok:
                    act = None
                    if cur in ('todo', 'partial', ''):
                        act = 'mark done'
                        if apply:
                            txt = f'{VERIFY_NOTE} ({stamp}, Atera KB): {ev}.'
                            def go(sid=sid, txt=txt):
                                c = step(g, k, sid); cc = (c.get('Status') or 'todo').strip()
                                if cc in ('done', 'skipped', 'needs_input', 'in_progress'): return
                                g.update('steps', c, {'Status': 'done', 'StatusBy': WHO, 'StatusAtIso': now(), 'BotResult': txt[:60000],
                                                      'Notes': ((c.get('Notes') or '') + '\n' + f'[{now()} {WHO}] {txt}').strip(), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
                            with_retry(go); event(g, k, sid, f'status → done ({VERIFY_NOTE}, Atera KB)')
                        out['marked'].append({'instance': k, 'step': sid, 'item': None, 'to': 'done', 'evidence': ev})
                    add(sid, None, True, ev, act or f'already {cur}')
                else:
                    add(sid, None, False, ev, f'left {cur}')
    return out

def cynet_script_ready(iid):
    base = pathlib.Path(os.environ.get('CYNET_SECRETS_DIR') or '/workspace/onboarding/state/secrets')
    try: return (base / f'{iid}-cynet-install').stat().st_size > 0
    except OSError: return False


def cynet_finish_cmd(g, iid, apply=False):
    """nc-3.1 completion: the client's Cynet group exists (exact Atera customer name, AlphaCIS Clients site) -> generate the per-group install command into the
    box-only secrets file (always, whatever the push mode; never printed) -> with --apply mark nc-3.1 done with 'Group #<id>; install script ready' via set-status
    (ticket-sync logs it, needs_input is cleared). No Atera 'Cynet Token' field is read or written. The install command is what nc-3.3 uses to push later."""
    i = instance(g, iid)
    out = {'ok': False, 'instance': iid, 'name': i.get('Title')}
    if not atera_linked(i): return dict(out, reason='no_atera_customer')
    sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
    import cynet_api as C
    buf = io.StringIO()
    try:
        atera_name = C.atera_customer(atera_info(i)[0])
        name = cynet_group_name(i, atera_name)
        out['group_name'] = name
        if name != atera_name: out['atera_name'] = atera_name; out['group_name_override'] = True
        class _A: parent_guid = None; clients_guid = None
        with contextlib.redirect_stdout(buf):
            path, gid = C.ensure_install_script(_A(), name, iid)
    except SystemExit as e:
        try: err = json.loads(buf.getvalue()).get('error')
        except Exception: err = None
        return dict(out, reason=err or 'cynet_error', detail=f'exit {e.code}')
    except Exception as e:
        return dict(out, reason='cynet_error', detail=str(e)[:160])
    out.update(ok=True, group_id=gid, install_script_ready=cynet_script_ready(iid), printed=False)
    if not out['install_script_ready']: return dict(out, ok=False, reason='install_script_missing')
    res = f'Group #{gid}; install script ready'
    out['result'] = res
    try: cynet_publish_script_flag(g, iid=iid)
    except (Exception, SystemExit): pass
    if apply:
        A = argparse.Namespace(instance=iid, step='nc-3.1', status='done', queue='completed', result=res, result_file=None)
        r = set_status_cmd(g, A); out['set_status'] = r.get('set'); out['ticket_sync'] = r.get('ticket_sync')
    return out


def cynet_push_cmd(g, iid, mode):
    """Set one client's 'Grokbot pushes Cynet' toggle (on | off) by appending a note line (latest wins; same line the guide's toggle writes) and an event that records who."""
    def go():
        cur = instance(g, iid)
        g.update('instances', cur, {'Notes': ((cur.get('Notes') or '').rstrip() + ('\n' if (cur.get('Notes') or '').strip() else '') + f'[{now()} {WHO}] Grokbot pushes Cynet: {mode}').strip(), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
    with_retry(go); event(g, iid, '', f'Grokbot pushes Cynet set to {mode} by {WHO}')
    return {'ok': True, 'instance': iid, 'grokbot_pushes_cynet': mode, 'master_switch': 'on' if cynet_push_master() else 'off',
            'effective': 'push allowed' if mode == 'on' and cynet_push_master() else 'manual install (no push)'}


def publish_cynet_settings(g, dry_run=False):
    """Mirror the master switch into a '_settings' row of the steps list so the guide can show 'Cynet push paused (all clients)'. Written only when it changes."""
    want = 'on' if cynet_push_master() else 'off'
    rows = g.items('steps', f'fields/OnbInstanceId eq {q(CYNET_SETTINGS_ID)}')
    row = next((r for r in rows if r.get('StepId') == 'cynet-push'), None)
    if row and (row.get('Notes') or '') == want: return {'master': want, 'changed': False}
    if dry_run: return {'master': want, 'changed': True, 'dry_run': True}
    f = {'Notes': want, 'Detail': json.dumps({'master': want, 'at': now()}), 'UpdatedByName': WHO, 'UpdatedAtIso': now()}
    if row: g.update('steps', row, f)
    else: g.create('steps', dict(f, Title='Settings (Cynet push master switch, written by Grok Bot)', OnbInstanceId=CYNET_SETTINGS_ID, StepId='cynet-push', Sort=0, Status='skipped', BotQueue='', Tag='', Approved=False, ApprovalRequired=False, IsCustom=False))
    return {'master': want, 'changed': True}


# ---------- NB-40: hourly Atera endpoint discovery (shell watcher) ----------
DISCOVERY_STATE = pathlib.Path(os.environ.get('ONB_DISCOVERY_STATE') or '/workspace/onboarding/state/atera-discovery.json')
DISCOVERY_EVERY = datetime.timedelta(seconds=int(os.environ.get('ONB_DISCOVERY_EVERY_SECONDS') or '3600'))
DISCOVERY_NOTE_ONLY = 'discovery:'


def _disc_load():
    try: return json.loads(DISCOVERY_STATE.read_text())
    except Exception: return {}


def _disc_save(d):
    DISCOVERY_STATE.parent.mkdir(parents=True, exist_ok=True)
    tmp = DISCOVERY_STATE.with_suffix('.tmp'); tmp.write_text(json.dumps(d, indent=1, ensure_ascii=False)); tmp.replace(DISCOVERY_STATE)


def _norm_key(name):
    return (name or '').strip().lower()


NOTE_HEAD_RE = re.compile(r'(?m)^\[\d{4}-\d{2}-\d{2}T[^\]]*Z [^\]]+\]')


def set_machines_supported(notes, n, why_line):
    """Set 'Machines supported' to n in the instance notes. If the latest block is a confirmed 'Customer details' block, the line goes inside it
    (the app replaces the whole profile with that block, so a line outside it would be lost). Otherwise it is a bare line. why_line is appended as a stamped note."""
    raw = (notes or '').rstrip()
    heads = list(NOTE_HEAD_RE.finditer(raw))
    placed = False
    if heads:
        last = heads[-1]
        block_start = last.end()
        body = raw[block_start:]
        first = next((l for l in body.split('\n') if l.strip()), '')
        if first.strip().startswith('Customer details'):
            lines = body.split('\n'); out = []; done = False
            for l in lines:
                if not done and re.match(r'^\s*Machines supported:\s*(\d+)?\s*$', l):
                    out.append(f'Machines supported: {n}'); done = True
                else:
                    out.append(l)
            if not done: out.append(f'Machines supported: {n}')
            raw = raw[:block_start] + '\n'.join(out).rstrip()
            placed = True
    if not placed:
        raw = (raw + '\n' + f'Machines supported: {n}').strip()
    return (raw.rstrip() + '\n' + why_line).strip()


def discover_atera_endpoints(g, force=False, dry_run=False):
    """Hourly, for every active non-archived onboarding with an Atera customer link, whether or not the guide is open: pull this customer's Atera agents
    (fresh), refresh the machines table + counts on nc-4.2 / nc-3.agents, raise 'Machines supported' when it is blank or below the Atera count, record
    newly seen machines as an event, then run cynet-manual-sync (manual / toggle-Off clients: new unticked boxes) and cynet-retrigger (push-On clients).
    Cost: one Atera agents call per client per hour (Atera only); Cynet reads only when a client has Atera agents. Returns {'ran': False} when not due."""
    st = _disc_load()
    last = parse_iso_dt(st.get('last_run'))
    if not force and last and now_dt() - last < DISCOVERY_EVERY:
        return {'ran': False, 'next_due_in_min': int((DISCOVERY_EVERY - (now_dt() - last)).total_seconds() // 60)}
    out = {'ran': True, 'dry_run': dry_run, 'clients': [], 'errors': []}
    seen_all = st.setdefault('seen', {})
    insts = {x['OnbInstanceId']: x for x in g.items('instances')}
    for k, i in insts.items():
        if not k or k.startswith('_') or i.get('Archived') or i.get('Track') != 'new-client' or not atera_linked(i):
            continue
        rec = {'instance': k, 'name': i.get('Title')}
        try:
            n, names = atera_agents_cached(atera_info(i)[0], fresh=True)
            if n is None:
                rec['outcome'] = 'could not read Atera agents'; out['errors'].append(rec); continue
            rec['atera_count'] = n
            seen = seen_all.get(k)
            baseline = seen is None
            new = [] if baseline else [x for x in names if _norm_key(x) not in {_norm_key(y) for y in seen}]
            rec['new_machines'] = new
            rec['baseline'] = baseline
            expected = expected_machines(i.get('Notes'))
            rec['machines_supported_before'] = expected
            if n >= 1 and (expected is None or n > expected):
                rec['machines_supported_after'] = n
                if not dry_run:
                    def go(i=i, n=n, expected=expected):
                        cur = instance(g, i['OnbInstanceId'])
                        raw = cur.get('Notes') or ''
                        why = f"[{now()} {WHO}] Hourly Atera discovery: Machines supported " + ('was blank' if expected is None else f'was {expected}') + f'; Atera shows {n} agent(s)'
                        g.update('instances', cur, {'Notes': set_machines_supported(raw, n, why), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
                    with_retry(go)
                    event(g, k, '', f"Machines supported set to {n} (hourly Atera discovery; was {'blank' if expected is None else expected})")
            if new and not dry_run:
                event(g, k, '', f"hourly Atera discovery: {len(new)} new machine(s) seen: " + ', '.join(new)[:400])
            if n >= 1 or baseline:
                seen_all[k] = sorted({_norm_key(x) for x in (seen or [])} | {_norm_key(x) for x in names}) if not baseline else sorted({_norm_key(x) for x in names})
            # machines table + counts on the two agent-check rows (status is applied by the watcher only while the guide is viewed, as before)
            if not dry_run:
                try:
                    ar = agent_rollout_cmd(g, k, which=None, write_detail=True, apply_status=False)
                    rec['cynet_count'] = ar.get('cynet_count')
                    rec['table'] = 'updated'
                except (Exception, SystemExit) as e:
                    rec['table'] = 'error: ' + str(e)[:120]
            if cynet_manual(i):
                ms = cynet_manual_sync(g, iid=k, dry_run=dry_run)
                rec['cynet_manual_sync'] = ms['manual_clients']
            else:
                rt = cynet_retrigger(g, iid=k, dry_run=dry_run, fresh=False)
                rec['cynet_retrigger'] = rt['reopened']
            out['clients'].append(rec)
        except (Exception, SystemExit) as e:
            rec['outcome'] = 'error: ' + str(e)[:200]; out['errors'].append(rec)
    try: out['atera_data'] = atera_data_sync(g, dry_run=dry_run, fresh=True)   # contacts (tick + main contact) ride the same hour; one bulk /contacts read, skipped when nobody needs it
    except (Exception, SystemExit) as e: out['atera_data_error'] = str(e)[:160]
    if not dry_run:
        st['last_run'] = now(); _disc_save(st)
    out['ok'] = not out['errors']
    return out


def cynet_retrigger(g, iid=None, dry_run=False, fresh=True):
    """Re-open the Cynet push (nc-3.3) and the Cynet check (nc-3.agents) when Atera shows machines that are not in the client's Cynet group yet
    (new agents appeared after the first push). Only touches onboardings whose nc-3.1 is complete and whose nc-3.3 / nc-3.agents is done, N/A-free and idle;
    a step that is already todo / queued / running is left alone. Safe to call from the hourly Atera discovery or by hand. Never deploys anything itself:
    the reopened nc-3.3 is queued by auto-queue and the runner pushes only to cynet-targets."""
    out = []
    insts = {x['OnbInstanceId']: x for x in g.items('instances')}
    allrows = {}
    for r in g.items('steps'): allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
    allrows = drop_cynet_rows(g, allrows)
    for k, i in insts.items():
        if (iid and k != iid) or i.get('Archived') or not auto_run_enabled(i): continue
        rows = allrows.get(k, {})
        if not cynet_anytime(i.get('Track'), rows) or not atera_linked(i) or cynet_manual(i): continue
        c1, c3 = rows.get('nc-3.1'), rows.get('nc-3.3')
        if not c1 or not c3 or (c1.get('Status') or 'todo') != 'done' or (c3.get('Status') or 'todo') != 'done': continue   # N/A (skipped) means no Cynet for this client
        n = atera_agent_count(atera_info(i)[0], fresh=fresh)
        if not n: continue
        t = cynet_targets_cmd(g, k)
        rec = {'instance': k, 'name': i.get('Title'), 'atera_count': t.get('atera_count'), 'new_machines': [m['machine'] for m in t.get('targets', [])]}
        if not t.get('ok') or not t.get('targets'): continue
        rec['outcome'] = 'would_reopen' if dry_run else 'reopened'
        out.append(rec)
        if dry_run: continue
        for sid in ('nc-3.3', 'nc-3.agents'):
            r = rows.get(sid)
            if not r or (r.get('Status') or 'todo') not in ('done', 'partial'): continue
            def go(k=k, sid=sid):
                cur = step(g, k, sid)
                g.update('steps', cur, {'Status': 'todo', 'StatusBy': WHO, 'StatusAtIso': now(), 'BotQueue': '', 'UpdatedByName': WHO, 'UpdatedAtIso': now(),
                    'Notes': ((cur.get('Notes') or '') + '\n' + f"[{now()} {WHO}] Reopened: Atera shows {len(rec['new_machines'])} machine(s) not in the client's Cynet group yet.").strip()})
            with_retry(go)
            event(g, k, sid, f"reopened: {len(rec['new_machines'])} new Atera machine(s) without Cynet")
    return {'ok': True, 'dry_run': dry_run, 'reopened': out}


def _norm_name(x):
    return re.sub(r'[^a-z0-9]+', '', (x or '').lower())


def agent_rollout_cmd(g, iid, which=None, write_detail=False, apply_status=False):
    """Agent check: Atera (nc-4.2) and/or Cynet (nc-3.agents) vs Machines supported, plus a per-machine list.
    --write-detail updates Detail.machines / checked_at. --apply-status also sets Status/BotResult
    (a partial step becomes done when the count reaches expected). Without those flags, nothing is written."""
    step_aliases = {'atera': 'nc-4.2', 'cynet': 'nc-3.agents', 'nc-4.2': 'nc-4.2', 'nc-3.agents': 'nc-3.agents'}
    which = step_aliases.get(which or '') or None
    i = instance(g, iid)
    out = _atera_counts(g, i)
    expected = out.get('expected')
    if out.get('reason') in ('no_atera_customer', 'atera_error'):
        if which:
            out['step'] = which
        return out
    if out.get('reason') == 'no_expected':
        if which:
            out['step'] = which
        if write_detail or apply_status:
            out['detail_written'] = write_machine_detail(g, i, out.get('machines') or [], out.get('checked_at'))
            out['writes'] = bool(out['detail_written'])
        return out
    atera_n, cynet_n = out.get('atera_count'), out.get('cynet_count')
    a_rec, a_why = agent_verdict(atera_n, expected)
    c_rec, c_why = agent_verdict(cynet_n, expected)
    steps = {
        'nc-4.2': {'recommended': a_rec, 'reason': a_why, 'waiting': a_why == 'waiting',
                   'result': agent_result_text('Atera', atera_n, expected), 'count': atera_n},
        'nc-3.agents': {'recommended': c_rec, 'reason': c_why, 'waiting': c_why == 'waiting',
                        'result': agent_result_text('Cynet', cynet_n, expected), 'count': cynet_n,
                        'cynet_reason': out.get('cynet_reason')},
    }
    out['steps'] = steps
    if which:
        one = steps[which]
        out.update(step=which, recommended=one['recommended'], reason=one['reason'],
                   waiting=one['waiting'], result=one['result'])
    if write_detail or apply_status:
        out['detail_written'] = write_machine_detail(g, i, out.get('machines') or [], out.get('checked_at'))
        out['writes'] = bool(out['detail_written'])
    if apply_status and out.get('steps'):
        have = {s.get('StepId'): s for s in steps_of(g, i.get('OnbInstanceId'))}
        updates = []
        for sid, one in out['steps'].items():
            s = have.get(sid)
            if not s:
                continue
            patch = apply_agent_status(g, i, sid, one.get('recommended'), one.get('result'), s)
            if patch:
                updates.append({'step': sid, 'status': patch.get('Status') or s.get('Status'),
                                'result': patch.get('BotResult') or one.get('result')})
        out['status_updates'] = updates
        if updates:
            out['writes'] = True
    return out


def sync_catalog_steps(g, iid=None, dry_run=False):
    """Add catalog steps missing from existing non-archived, non-legacy onboardings (as todo).
    Also repairs Sort (guide_order) and Title from the catalog on existing non-custom rows.
    Never changes Status, BotQueue, or BotResult."""
    cat, leg = catalog(), legacy_catalog()
    added, updated, skipped = [], [], []
    for i in g.items('instances'):
        inst = i.get('OnbInstanceId')
        if iid and inst != iid:
            continue
        if i.get('Archived'):
            skipped.append({'instance': inst, 'reason': 'archived'})
            continue
        track = i.get('Track')
        t = (cat.get('tracks') or {}).get(track) or {}
        if not t.get('steps'):
            skipped.append({'instance': inst, 'reason': 'unknown_track'})
            continue
        rows = {s.get('StepId'): s for s in steps_of_raw(g, inst)}   # raw: hidden Best Fit IT Cynet rows still count as present (never re-created)
        new_ids = [s['id'] for s in t.get('steps', [])]
        old_ids = [s['id'] for s in ((leg or {}).get('tracks', {}).get(track) or {}).get('steps', [])]
        if set(rows) & (set(old_ids) - set(new_ids)):
            skipped.append({'instance': inst, 'reason': 'legacy'})
            continue
        order = _catalog_ids(cat, leg, track, {s['id']: {} for s in t['steps']})
        rank = {sid: n for n, sid in enumerate(order)}
        for sdef in t['steps']:
            sid = sdef['id']
            want_sort = rank.get(sid, sdef.get('sort', 0))
            want_title = (sdef.get('title') or sid)[:200]
            if sid not in rows:
                rec = {'instance': inst, 'step': sid, 'title': want_title, 'sort': want_sort}
                added.append(rec)
                if dry_run:
                    continue
                ts = now()
                g.create('steps', {
                    'Title': want_title, 'OnbInstanceId': inst, 'StepId': sid,
                    'Sort': want_sort, 'Section': sdef.get('section') or '',
                    'StepGroup': sdef.get('group'), 'Tag': sdef.get('tag') or 'BOT', 'Auto': sdef.get('auto') or '',
                    'ApprovalRequired': bool(sdef.get('approval')), 'Approved': False, 'Status': 'todo',
                    'BotQueue': '', 'BotResult': '', 'Notes': '', 'IsCustom': False,
                    'UpdatedByName': WHO, 'UpdatedAtIso': ts,
                })
                event(g, inst, sid, f'added missing catalog step {sid}')
                continue
            cur = rows[sid]
            if cur.get('IsCustom'):
                continue
            patch = {}
            if cur.get('Sort') != want_sort:
                patch['Sort'] = want_sort
            if (cur.get('Title') or '') != want_title:
                patch['Title'] = want_title
            if not patch:
                continue
            rec = {'instance': inst, 'step': sid, 'title': want_title, 'sort': want_sort,
                   'changed': sorted(patch)}
            updated.append(rec)
            if dry_run:
                continue
            patch.update(UpdatedByName=WHO, UpdatedAtIso=now())
            g.update('steps', cur, patch)
            event(g, inst, sid, 'repaired catalog ' + ' and '.join(sorted(k.lower() for k in rec['changed'])))
    return {'ok': True, 'dry_run': dry_run, 'added': added, 'updated': updated, 'skipped': skipped}



AUTO_POLICY_NOTE = 'auto-policy: no approval needed'


def policy_logged(g, iid, sid, s):
    """True when the auto-policy line was already recorded for this step (older rows carry it in the notes, newer ones in the activity log)."""
    if AUTO_POLICY_NOTE in (s.get('Notes') or ''): return True
    try:
        return any((e.get('StepId') or '') == sid and AUTO_POLICY_NOTE in (e.get('Title') or '') for e in g.items('events', f'fields/OnbInstanceId eq {q(iid)}'))
    except Exception:
        return False


def set_status_cmd(g, A):
    """set-status (also used by existing-record --apply). A needs instance, step, status, queue, result, result_file."""
    if not (A.status or A.queue or A.result is not None or A.result_file): raise SystemExit('nothing to set')
    res = pathlib.Path(A.result_file).read_text() if A.result_file else A.result

    def go():
        s = step(g, A.instance, A.step); f = {'UpdatedByName': WHO, 'UpdatedAtIso': now()}
        i = instance(g, A.instance); d = detail(catalog(), i.get('Track'), s, legacy_catalog()); man = step_is_manual(i, s, d)
        if man and A.queue in ('queued', 'running'):
            raise SystemExit(f"refused: {A.step} is a manual step (a person does it; all client emails are sent by hand). The bot never queues or starts it.")
        if A.status == 'partial' and A.step not in PARTIAL_COMPLETE:
            raise SystemExit(f"refused: only nc-4.2, nc-3.agents and nc-3.data may be marked partial (a partial check counts as complete). Use done or skipped (N/A).")
        gi = gate_info(g, i, s, d, man, catalog()); gated = gi['gate'] and not s.get('Approved')
        if A.status == 'done' and A.step == CYNET_PUSH_STEP and cynet_manual(i) and not checklist_def(d, s, i):
            raise SystemExit("refused: this client's Cynet install is MANUAL and the Atera machine list is not on the step yet (cynet-manual-sync adds it); Grokbot never marks it done itself.")
        if A.status == 'done':
            open_ck = checklist_open_items(d, s, i)
            if open_ck:
                ids = ', '.join(it['id'] for it in open_ck)
                raise SystemExit(
                    f"refused: {A.step} has {len(open_ck)} open checklist item(s) ({ids}). "
                    f"Mark each Done or N/A first: botctl checklist {A.instance} {A.step} ITEM --status done|skipped. "
                    f"N/A (skipped) items are satisfied and do not block the parent step."
                )
        if gated and (A.status == 'done' or A.queue == 'completed'):
            why = 'it is a held step (purchase / report recipients / contact creation)' if gi['hold'] else \
                  (f"the requester ({gi['requester'] or 'unknown'}) is not covered by the auto-approval policy (@alphacis.com or guest)")
            raise SystemExit(f"refused: {A.step} still needs the approval tick in the app because {why}. Set needs_input with what must be approved.")
        if gi['gated'] and not gi['gate'] and not s.get('Approved') and (A.queue in ('running', 'completed') or A.status == 'done') and not policy_logged(g, A.instance, A.step, s):
            msg = f"auto-policy: no approval needed for {A.step}; requester {gi['auto_policy']}. Duplicate checks and the other safety rules still apply."
            # The auto-policy line is an activity-log entry only. It is NOT written to the step notes: the guide shows the LAST note as the
            # 'Needs input: ...' reason, so an approval note there hid the real reason (e.g. nc-3.1 waiting on a Cynet-safe name). It never sets a status.
            f['_policy_event'] = msg
        if A.status: f.update(Status=A.status, StatusBy=WHO, StatusAtIso=now())
        if A.queue: f['BotQueue'] = '' if A.queue == 'none' else A.queue
        if res is not None: f['BotResult'] = res[:60000]
        pe = f.pop('_policy_event', None)
        g.update('steps', s, f); f['_policy_event'] = pe; return f
    f = with_retry(go)
    if f.get('_policy_event'): event(g, A.instance, A.step, f['_policy_event'])
    event(g, A.instance, A.step, ', '.join(x for x in (f"status → {A.status}" if A.status else '', f"bot {A.queue}" if A.queue else '', 'result updated' if res is not None else '') if x))
    out = {'ok': True, 'set': {k: v for k, v in f.items() if k not in ('BotResult', 'Notes', '_policy_event')}}
    if A.status:   # step status changed: add the Atera ticket comment now (a failure never undoes the status change)
        ts = ticket_sync_all(g, iid=A.instance)
        out['ticket_sync'] = [{k: v for k, v in r.items() if k in ('action', 'ticket_id', 'comments', 'resolved', 'reason')} for r in ts['results']]
    return out


# ---------- name directory: a read-only cache of Atera client / contact names for the + New client form ----------
# The browser cannot call Atera (no CORS, no key), so this loop writes names, ids, domains and e-mails (no secrets, no phones or
# addresses) into rows of the existing OnboardingSteps list under OnbInstanceId '_name-directory' (every instance loop ignores them).
# 'customers' holds the client list; 'contacts-N' hold the contacts as gzip+base64 JSON. No new SharePoint list or column is needed,
# so nothing breaks when the rows are missing: the form then simply shows no suggestions and the watcher still checks live Atera.
DIR_ID = '_name-directory'
DIR_MAX_AGE = 600        # seconds between refreshes by the watcher
DIR_CHUNK = 40000        # max base64 characters per contacts row (a SharePoint text column holds ~63,000)


def build_directory(W):
    customers = live_customers(W); contacts = live_contacts(W)
    by = {}
    for c in contacts: by.setdefault(str(c['cust']), []).append([c['id'], c['name'], c['email']])
    return customers, by


def _pack(obj):
    return base64.b64encode(gzip.compress(json.dumps(obj, separators=(',', ':'), ensure_ascii=False).encode('utf-8'), 9, mtime=0)).decode()


def directory_rows(g):
    return {r.get('StepId'): r for r in g.items('steps', f'fields/OnbInstanceId eq {q(DIR_ID)}')}


def directory_age(rows):
    r = rows.get('customers')
    if not r: return None
    try: return (now_dt() - parse_iso_dt(r.get('UpdatedAtIso'))).total_seconds()
    except Exception: return None


def refresh_directory(g, force=False, dry_run=False, max_age=DIR_MAX_AGE):
    """Rebuild the cache rows from live Atera when older than max_age (or forced). Writes only changed rows; always bumps the freshness stamp."""
    sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent)); import atera_write as W
    rows = directory_rows(g); age = directory_age(rows)
    if not force and age is not None and age < max_age: return {'refreshed': False, 'age_seconds': int(age)}
    customers, by = build_directory(W)
    # chunk the contacts by client so a row holds whole clients
    parts, cur, curlen = [], {}, 0
    for cid, lst in sorted(by.items(), key=lambda kv: int(kv[0]) if kv[0].isdigit() else 0):
        cur[cid] = lst; curlen += len(json.dumps(lst))
        if curlen > 70000: parts.append(cur); cur, curlen = {}, 0
    if cur: parts.append(cur)
    packed = [_pack(p_) for p_ in parts]
    while any(len(x) > DIR_CHUNK for x in packed):   # safety: split further
        parts = [dict(list(p_.items())[:max(1, len(p_) // 2)]) for p_ in parts] + [dict(list(p_.items())[max(1, len(p_) // 2):]) for p_ in parts if len(p_) > 1]
        packed = [_pack(p_) for p_ in parts]
    ts = now()
    docs = {'customers': {'v': 1, 'at': ts, 'parts': len(packed), 'n_contacts': sum(len(v) for v in by.values()), 'c': [[c['id'], c['name'], c['domain']] for c in customers]}}
    for n, x in enumerate(packed, 1): docs[f'contacts-{n}'] = {'v': 1, 'at': ts, 'fmt': 'gz+b64', 'd': x}
    out = {'refreshed': True, 'customers': len(customers), 'contacts': sum(len(v) for v in by.values()), 'contact_rows': len(packed), 'dry_run': dry_run}
    if dry_run: return out
    written = 0
    for sid, doc in docs.items():
        txt = json.dumps(doc, separators=(',', ':'), ensure_ascii=False)
        h = hashlib.sha1(re.sub(r'"at":"[^"]*"', '', txt).encode()).hexdigest()[:12]
        row = rows.get(sid)
        if row and (row.get('Notes') or '') == h and sid != 'customers': continue
        f = {'Detail': txt, 'Notes': h, 'UpdatedByName': WHO, 'UpdatedAtIso': ts}
        if row and sid == 'customers' and (row.get('Notes') or '') == h:
            g.update('steps', row, {'UpdatedByName': WHO, 'UpdatedAtIso': ts}); continue   # same names: only the freshness stamp changes. Detail is rewritten when names change
        if row: g.update('steps', row, f)
        else: g.create('steps', dict(f, Title='Name directory (cache of Atera names, written by Grok Bot)', OnbInstanceId=DIR_ID, StepId=sid, Sort=0, Status='skipped', BotQueue='', Tag='', Approved=False, ApprovalRequired=False, IsCustom=False))
        written += 1
    for sid, row in rows.items():   # contact rows beyond the new count: empty them (rows are never deleted)
        if sid.startswith('contacts-') and sid not in docs and (row.get('Detail') or ''): g.update('steps', row, {'Detail': '', 'Notes': '', 'UpdatedAtIso': ts}); written += 1
    out['rows_written'] = written
    return out


# ---------- existing-record: step runner helper for nc-1.3 Atera, nc-2.1 QuickBooks, nc-3.1 Cynet ----------
EXISTING_STEP = {'atera': 'nc-1.3', 'quickbooks': 'nc-2.1', 'cynet': 'nc-3.1'}
SYSTEM_LABEL = {'atera': 'Atera', 'quickbooks': 'QuickBooks', 'cynet': 'Cynet'}


def existing_record_cmd(g, A):
    """Decide whether the customer already exists in a system, from LIVE data. Read-only unless --apply.
      link       -> the record exists (linked id, or exactly one exact normalised-name / same-domain match). With --apply the step is
                    marked done with 'Existing <System> record #<id> linked'. (Cynet: run cynet-finish instead, which also generates the install script.)
      ambiguous  -> only similar names (or several exact ones): --apply sets needs_input listing them. Nothing is linked.
      create     -> nothing similar exists: the step may create the record as before."""
    N = _nm(); sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
    i = instance(g, A.instance); name = (i.get('Title') or '').strip(); req = parse_request(i.get('Notes')); domain = (req.get('Domain') or '').strip().lower()
    system = A.system; sid = A.step or EXISTING_STEP[system]; linked = None; records = []
    if system == 'atera':
        import atera_write as W
        linked = (atera_info(i)[0] or None)
        records = live_customers(W)
    elif system == 'cynet':
        import atera_write as W, cynet_api as C
        aid = atera_info(i)[0]
        if aid and str(aid).isdigit():
            try: _, cur = W.http('GET', f'/customers/{int(aid)}'); name = (cur.get('CustomerName') or name).strip() or name   # the Cynet group is named exactly like the Atera customer
            except (Exception, SystemExit): pass
        name = cynet_group_name(i, name)   # approved Cynet-safe name, when there is one
        records = [{'id': x.get('DbId'), 'name': x.get('Name') or '', 'domain': ''} for x in C.list_groups(argparse.Namespace(parent_guid=None, clients_guid=None))]
    elif system == 'quickbooks':
        src = A.candidates_file and pathlib.Path(A.candidates_file).read_text() or A.candidates or '[]'
        try: raw = json.loads(src)
        except ValueError: raise SystemExit('--candidates must be JSON: [{"id": "58", "name": "Carlisle Inc."}, ...] (the customers you found by searching QuickBooks)')
        records = [{'id': x.get('id') if 'id' in x else x.get('Id'), 'name': x.get('name') or x.get('DisplayName') or x.get('CompanyName') or '', 'domain': ''} for x in raw]
        if A.linked_id: linked = A.linked_id
    dec = N.decide_record(system, linked, records, name, domain if system == 'atera' else '')
    out = {'ok': True, 'system': SYSTEM_LABEL[system], 'step': sid, 'instance': A.instance, 'looked_for': name, 'checked_records': len(records), **{k: dec[k] for k in ('decision', 'id', 'name', 'why')},
           'candidates': [{k: m.get(k) for k in ('id', 'name', 'score', 'why', 'strong')} for m in dec['candidates']]}
    if dec['decision'] == 'link':
        out['result_text'] = f"Existing {SYSTEM_LABEL[system]} record #{dec['id']} linked" + (f" ({dec['name']})" if dec.get('name') else '') + f" ({dec['why']}). Nothing was created."
        out['next'] = 'continue to the next step: run with --apply to mark this step done' + (' (for Cynet use: botctl cynet-finish INSTANCE --apply, which also generates the install script)' if system == 'cynet' else '')
    elif dec['decision'] == 'ambiguous':
        lst = '; '.join(f"#{m['id']} {m['name']} ({m['score']}%, {m['why']})" for m in dec['candidates'])
        out['result_text'] = f"Possible existing {SYSTEM_LABEL[system]} record(s) found, but not an exact match: {lst}. Choose one to link or say 'create new'."
        out['next'] = 'ask a person (needs_input); do not create anything'
    else:
        out['result_text'] = ''; out['next'] = f'no similar {SYSTEM_LABEL[system]} record exists: continue with the normal create flow for this step'
    if not A.apply or dec['decision'] == 'create': return out
    if system == 'atera' and dec['decision'] == 'link' and not (atera_info(i)[0] or None) and atera_info(i)[1] in ('none',):
        def go():
            cur = instance(g, A.instance); g.update('instances', cur, {'AteraCustomerId': str(dec['id']), 'UpdatedByName': WHO, 'UpdatedAtIso': now(),
                'Notes': ((cur.get('Notes') or '') + '\n' + f"[{now()} {WHO}] Existing Atera customer #{dec['id']} linked by the step runner (no customer created).").strip()})
        with_retry(go); out['linked_on_instance'] = True
    ns = argparse.Namespace(instance=A.instance, step=sid, result_file=None, result=out['result_text'],
                            status='done' if dec['decision'] == 'link' else 'needs_input', queue='completed' if dec['decision'] == 'link' else 'none')
    out['set_status'] = set_status_cmd(g, ns)
    return out



# ---------- remove-instance: delete one onboarding from THIS TOOL only ----------
REMOVE_AUDIT = pathlib.Path(os.environ.get('ONB_REMOVE_AUDIT') or '/workspace/onboarding/state/remove-instance-audit.jsonl')


def remove_instance_cmd(g, iid, confirm, dry_run=False, by='botctl'):
    """Delete the instance row plus its OnboardingSteps and OnboardingEvents rows. Never calls Atera, QuickBooks or Cynet, never touches another
    instance, the '_name-directory' cache rows or any Atera ticket (ticket-sync and the watcher simply stop seeing the instance).
    Requires --confirm to equal the instance's name exactly. Writes one audit line to state/remove-instance-audit.jsonl."""
    if not iid or iid.startswith('_'): raise SystemExit('refused: not a client onboarding id')
    i = instance(g, iid)
    name = (i.get('Title') or '')
    if (confirm or '') != name: raise SystemExit(f'refused: --confirm must equal the onboarding name exactly ("{name}"). Nothing was removed.')
    steps = g.items('steps', f'fields/OnbInstanceId eq {q(iid)}'); events = g.items('events', f'fields/OnbInstanceId eq {q(iid)}')
    rec = {'ts': now(), 'by': by, 'instance': iid, 'name': name, 'atera_customer_id': atera_info(i)[0], 'atera_status': atera_info(i)[1], 'steps': len(steps), 'events': len(events),
           'tool_only': True, 'dry_run': dry_run, 'note': 'SharePoint onboarding rows only; Atera, QuickBooks, Cynet and any Atera ticket untouched'}
    if not dry_run:
        for kind, rows in (('steps', steps), ('events', events)):
            for r in rows: with_retry(lambda r=r, kind=kind: g.delete(kind, r))
        with_retry(lambda: g.delete('instances', i))
        try:
            REMOVE_AUDIT.parent.mkdir(parents=True, exist_ok=True)
            with REMOVE_AUDIT.open('a') as f: f.write(json.dumps(rec, default=str) + '\n')
        except OSError as e: rec['audit_warning'] = str(e)[:100]
    return dict(rec, ok=True, removed=not dry_run)



def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sp = ap.add_subparsers(dest='cmd', required=True)
    sp.add_parser('health')
    a = sp.add_parser('list-queue'); a.add_argument('--all', action='store_true')
    a = sp.add_parser('list-instances'); a.add_argument('--archived', action='store_true')
    a = sp.add_parser('show'); a.add_argument('instance')
    a = sp.add_parser('set-status'); a.add_argument('instance'); a.add_argument('step')
    a.add_argument('--status', choices=STATUSES); a.add_argument('--queue', choices=QSTATES + ['none'])
    a.add_argument('--result'); a.add_argument('--result-file')
    a = sp.add_parser('checklist'); a.add_argument('instance'); a.add_argument('step'); a.add_argument('item')
    a.add_argument('--status', required=True, choices=['done', 'skipped', 'todo'])
    a = sp.add_parser('note'); a.add_argument('instance'); a.add_argument('step'); a.add_argument('text')
    a = sp.add_parser('create-instance'); a.add_argument('--name', required=True); a.add_argument('--track', required=True); a.add_argument('--atera', default=''); a.add_argument('--brand', default='Alpha CIS', choices=['Alpha CIS', 'Best Fit IT'])
    a = sp.add_parser('cynet-group-name', help='show (or --set) the approved Cynet-safe group name override for one client, stored as an instance note line')
    a.add_argument('instance'); a.add_argument('--set', dest='set_name', default=None); a.add_argument('--approved-by', default='Allen')
    sp.add_parser('archive').add_argument('instance')
    sp.add_parser('policy-check').add_argument('email')
    a = sp.add_parser('ticket-sync'); a.add_argument('instance', nargs='?', default=''); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('auto-queue'); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('process-customer-requests'); a.add_argument('--dry-run', action='store_true'); a.add_argument('--max', type=int, default=5)
    a = sp.add_parser('watch-customer-requests'); a.add_argument('--every', type=int, default=60); a.add_argument('--max', type=int, default=5)
    a.add_argument('--dry-run', action='store_true'); a.add_argument('--rounds', type=int, default=0, help=argparse.SUPPRESS)
    sp.add_parser('catalog-info').add_argument('--track', default='new-client')
    a = sp.add_parser('directory-refresh'); a.add_argument('--force', action='store_true'); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('remove-instance'); a.add_argument('instance'); a.add_argument('--confirm', required=True, help='the onboarding name, exactly'); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('existing-record'); a.add_argument('instance'); a.add_argument('--system', required=True, choices=['atera', 'quickbooks', 'cynet'])
    a.add_argument('--step', default=None); a.add_argument('--candidates', default=None, help='quickbooks: JSON list of {id,name} found by searching QuickBooks'); a.add_argument('--candidates-file', default=None)
    a.add_argument('--linked-id', default=None, help='quickbooks: an id already recorded for this client'); a.add_argument('--apply', action='store_true', help='link: mark the step done; ambiguous: set needs_input')
    a = sp.add_parser('find-it-document'); a.add_argument('instance'); a.add_argument('--dest', default='')
    a = sp.add_parser('cynet-targets'); a.add_argument('instance'); a.add_argument('--mark-pushed', action='store_true', help='record the returned targets as pushed (after the install was dispatched)')
    a = sp.add_parser('cynet-manual-sync'); a.add_argument('--instance', default=None); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('discover-atera-endpoints'); a.add_argument('--force', action='store_true', help='run now even if the hourly interval has not passed'); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('cynet-finish'); a.add_argument('instance'); a.add_argument('--apply', action='store_true', help='mark nc-3.1 done: Group #id; install script ready')
    a = sp.add_parser('atera-data-apply'); a.add_argument('instance'); a.add_argument('--found', default=None, help='JSON list of {"name","username"} read from the Passwords tab (never passwords)'); a.add_argument('--found-file', default=None); a.add_argument('--attachments', type=int, default=None, help='number of files on the customer Attachments tab (count only, never names); may be given with --found or alone'); a.add_argument('--fail', default=None, help='the browser check could not run (reason)'); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('atera-data-sync'); a.add_argument('--instance', default=''); a.add_argument('--dry-run', action='store_true'); a.add_argument('--fresh', action='store_true', help='re-read Atera contacts now')
    a = sp.add_parser('atera-data-queue'); a.add_argument('--dry-run', action='store_true'); a.add_argument('--any-hour', action='store_true', help='ignore business hours')
    a = sp.add_parser('atera-verify', help='answer the checklist from Atera: check every step / item verifiable in Atera and (with --apply) mark verified ones complete; dry run by default')
    a.add_argument('--instance', default=''); a.add_argument('--apply', action='store_true'); a.add_argument('--browser-file', default='', help='JSON from the browser pass: [{atera_customer_id, passwords:[{name,username}], attachments:N}] (names/usernames only)'); a.add_argument('--archived', action='store_true', help='include archived clients')
    a = sp.add_parser('cynet-push-done'); a.add_argument('instance'); a.add_argument('--machine', action='append', help='machine(s) actually dispatched (default: the request\'s current targets)'); a.add_argument('--fail', help='the push could not run (reason, e.g. Atera browser signed out)')
    a = sp.add_parser('cynet-push'); a.add_argument('instance'); a.add_argument('mode', choices=['on', 'off'])
    a = sp.add_parser('cynet-retrigger'); a.add_argument('--instance', default=None); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('agent-rollout'); a.add_argument('instance'); a.add_argument('--step', default=None, choices=['nc-4.2', 'nc-3.agents', 'atera', 'cynet'])
    a.add_argument('--write-detail', action='store_true', help='save the machine list to Detail of nc-4.2 and nc-3.agents; does not change Status unless --apply-status')
    a.add_argument('--apply-status', action='store_true', help='also set Status/BotResult from the verdict (watcher: partial becomes done at N)')
    a = sp.add_parser('check-agents'); a.add_argument('--instance', default=''); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('backfill-auto-run'); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('sync-steps'); a.add_argument('--instance', default=''); a.add_argument('--dry-run', action='store_true')
    A = ap.parse_args(); out = None
    if A.cmd == 'catalog-info':   # offline: no SharePoint, no env vars
        print(json.dumps(catalog_info(catalog(), legacy_catalog(), A.track), indent=1)); return
    if A.cmd == 'watch-customer-requests':
        watch_customer_requests(A); return
    g = Graph()

    if A.cmd == 'health':
        site = g.req('GET', f'/sites/{g.site}?$select=id,displayName,webUrl'); lists = g.resolve()
        out = {'ok': True, 'site': site.get('displayName'), 'webUrl': site.get('webUrl'), 'lists': {g.names[k]: v for k, v in lists.items()},
               'instances': len(g.items('instances'))}
    elif A.cmd == 'list-queue':
        cat = catalog(); leg = legacy_catalog(); sts = ['queued', 'running'] if A.all else ['queued']
        flt = ' or '.join(f'fields/BotQueue eq {q(x)}' for x in sts)
        insts = {i['OnbInstanceId']: i for i in g.items('instances')}
        allrows = {}
        for r in g.items('steps'): allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
        allrows = drop_cynet_rows(g, allrows)
        out = []
        for s in drop_cynet_rows(g, g.items('steps', flt), insts):
            i = insts.get(s.get('OnbInstanceId'))
            if not i or i.get('Archived'): continue
            d = detail(cat, i.get('Track'), s, leg); man = step_is_manual(i, s, d)
            if man:   # never hand a manual step (client email, physical work) to the bot, whatever the old row says
                print(f"skipped manual step {s.get('StepId')} in {i['OnbInstanceId']}: a person does this one. Unqueue it in the app.", file=sys.stderr); continue
            wait = waiting_on(cat, leg, i.get('Track'), d, allrows.get(i['OnbInstanceId'], {}), s.get('StepId'), inst=i)
            gi = gate_info(g, i, s, d, man, cat); gate = gi['gate']
            ck = checklist_info(d, s, i)
            row = dict(slim(s), instance=i['OnbInstanceId'], instance_name=i.get('Title'), track=i.get('Track'), atera_customer_id=atera_info(i)[0], atera_status=atera_info(i)[1],
                            instance_notes=i.get('Notes'), method=d.get('method', []), inputs=d.get('inputs', []), done=d.get('done', ''), human=d.get('human', ''),
                            blocked=bool(wait), waiting_on=wait, gate_required=gate, hold=gi['hold'], gate_label=d.get('gate_label', '') if gate else '',
                            requester=gi['requester'], auto_policy=gi['auto_policy'],   # auto_policy non-empty = no approval needed (record it as approved_by)
                            approved_ok=(not gate) or bool(s.get('Approved')))
            if ck:
                row['checklist'] = ck['items']
                row['checklist_open'] = ck['open']
            if s.get('StepId') == DATA_CHECK_STEP:
                cid0 = atera_info(i)[0]; st0 = checklist_state_map(s)
                row['atera_data_check'] = {'url': f'https://app.atera.com/new/customer/{cid0}', 'tabs': ['Passwords', 'Attachments'], 'tab': 'Passwords', 'read_columns': ['Name', 'Username'], 'never_read': ['Password', 'any reveal / show / copy button', 'attachment file names or contents'],
                    'read_attachments': 'Open the Attachments tab on the same customer page and count the files listed. Report the COUNT only.',
                    'open_items': [it['id'] for it in checklist_def(d, s, i) if it['id'] != 'contacts' and st0.get(it['id']) not in ('done', 'skipped')],
                    'then': f'botctl atera-data-apply {i["OnbInstanceId"]} --found \'[{{"name":"...","username":"..."}}]\' --attachments <count>   (--attachments may be left out if the tab could not be read; or --fail "reason")'}
            if s.get('StepId') == CYNET_PUSH_STEP and cynet_push_request(s):
                row['on_demand_push'] = {k: cynet_push_request(s).get(k) for k in ('id', 'scope', 'devices', 'by', 'at')}
                row['on_demand_push']['how'] = 'ON-DEMAND (a person confirmed it in the guide; works with the toggle Off). Run: botctl cynet-targets <instance> (only the requested devices Atera still shows and Cynet does not), push ONLY those through Atera, then botctl cynet-push-done <instance> (or --fail "reason").'
            out.append(row)
        out.sort(key=lambda x: (x['instance'], x.get('UpdatedAtIso') or ''))
    elif A.cmd == 'list-instances':
        st = g.items('steps'); out = []
        st = drop_cynet_rows(g, st)
        for i in g.items('instances'):
            if i.get('Archived') and not A.archived: continue
            mine = [s for s in st if s.get('OnbInstanceId') == i['OnbInstanceId']]
            out.append({'id': i['OnbInstanceId'], 'name': i.get('Title'), 'track': i.get('Track'), 'atera_customer_id': atera_info(i)[0], 'atera_status': atera_info(i)[1],
                        'archived': bool(i.get('Archived')), 'auto_run': auto_run_enabled(i), 'progress': progress(mine, i), 'queued': sum(1 for s in mine if s.get('BotQueue') == 'queued')})
    elif A.cmd == 'show':
        i = instance(g, A.instance); st = steps_of(g, A.instance); cat = catalog(); leg = legacy_catalog(); rows = {s.get('StepId'): s for s in st}
        legmap = {x['id']: x.get('merged_into') for x in leg.get('tracks', {}).get(i.get('Track'), {}).get('steps', [])}
        steps = []
        for s in st:
            d, src = find_def(cat, leg, i.get('Track'), s.get('StepId')); d = detail(cat, i.get('Track'), s, leg) if s.get('IsCustom') else d
            man = step_is_manual(i, s, d) if not s.get('IsCustom') else s.get('Tag') not in BOT_TAGS
            gi = gate_info(g, i, s, d, man, cat); gate = gi['gate']
            rec = dict(slim(s), manual=man, gate_required=gate, hold=gi['hold'], requester=gi['requester'], auto_policy=gi['auto_policy'], gate_label=d.get('gate_label', '') if gate else '', depends=d.get('depends', []), waiting_on=waiting_on(cat, leg, i.get('Track'), d, rows, s.get('StepId'), inst=i),
                              definition=src, new_id=(legmap.get(s.get('StepId')) if src == 'legacy' else None))
            ck = checklist_info(d, s, i)
            if ck:
                rec['checklist'] = ck['items']
                rec['checklist_open'] = ck['open']
            det = parse_detail_obj(s)
            if det.get('machines') is not None:
                rec['machines'] = det.get('machines') or []
                rec['checked_at'] = det.get('checked_at')
            steps.append(rec)
        out = {'id': i['OnbInstanceId'], 'name': i.get('Title'), 'track': i.get('Track'), 'atera_customer_id': atera_info(i)[0], 'atera_status': atera_info(i)[1], 'notes': i.get('Notes'),
               'archived': bool(i.get('Archived')), 'auto_run': auto_run_enabled(i), 'progress': progress(st, i), 'steps': steps}
    elif A.cmd == 'set-status':
        out = set_status_cmd(g, A)
    elif A.cmd == 'checklist':
        def go():
            i = instance(g, A.instance)
            s = step(g, A.instance, A.step)
            d = detail(catalog(), i.get('Track'), s, legacy_catalog())
            items = checklist_def(d, s, i)
            if not any(it['id'] == A.item for it in items):
                known = ', '.join(it['id'] for it in items) or '(none on this step)'
                raise SystemExit(f"unknown checklist item {A.item} on {A.step}; known: {known}")
            detail_json = apply_checklist_status(s, A.item, A.status)
            label = 'N/A' if A.status == 'skipped' else ('reopened' if A.status == 'todo' else 'Done')
            g.update('steps', s, {'Detail': detail_json, 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
            return label
        label = with_retry(go)
        event(g, A.instance, A.step, f'checklist {A.item} → {label}')
        out = {'ok': True, 'step': A.step, 'item': A.item, 'status': A.status}
    elif A.cmd == 'cynet-group-name':
        refuse_if_bestfit(g, A.instance, 'cynet-group-name'); out = cynet_group_name_cmd(g, A.instance, A.set_name, A.approved_by)
    elif A.cmd == 'note':
        stamp = f"[{now()} {WHO}] {A.text}"

        def go():
            if A.step == '-':
                i = instance(g, A.instance); g.update('instances', i, {'Notes': ((i.get('Notes') or '') + '\n' + stamp).strip(), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
            else:
                s = step(g, A.instance, A.step); g.update('steps', s, {'Notes': ((s.get('Notes') or '') + '\n' + stamp).strip(), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
        with_retry(go); event(g, A.instance, '' if A.step == '-' else A.step, 'notes updated'); out = {'ok': True}
    elif A.cmd == 'policy-check':
        out = dict(policy(A.email, g), email=A.email)
    elif A.cmd == 'ticket-sync':
        out = ticket_sync_all(g, iid=(A.instance or None), dry_run=A.dry_run)
    elif A.cmd == 'auto-queue':
        out = auto_queue_steps(g, dry_run=A.dry_run)
    elif A.cmd == 'remove-instance':
        out = remove_instance_cmd(g, A.instance, A.confirm, dry_run=A.dry_run)
    elif A.cmd == 'directory-refresh':
        out = refresh_directory(g, force=A.force, dry_run=A.dry_run)
    elif A.cmd == 'existing-record':
        if A.system == 'cynet': refuse_if_bestfit(g, A.instance, 'existing-record --system cynet')
        out = existing_record_cmd(g, A)
    elif A.cmd == 'process-customer-requests':
        out = process_customer_requests(g, dry_run=A.dry_run, max_creates=A.max)
    elif A.cmd == 'find-it-document':
        out = find_it_document_cmd(g, A.instance, dest=A.dest)
    elif A.cmd == 'agent-rollout':
        apply = bool(getattr(A, 'apply_status', False))
        out = agent_rollout_cmd(g, A.instance, which=A.step, write_detail=bool(getattr(A, 'write_detail', False)) or apply, apply_status=apply)
    elif A.cmd == 'cynet-targets':
        refuse_if_bestfit(g, A.instance, 'cynet-targets')
        out = cynet_targets_cmd(g, A.instance, mark_pushed=bool(getattr(A, 'mark_pushed', False)))
    elif A.cmd == 'cynet-manual-sync':
        if A.instance: refuse_if_bestfit(g, A.instance, 'cynet-manual-sync')
        out = cynet_manual_sync(g, iid=(A.instance or None), dry_run=A.dry_run, fresh=True)
    elif A.cmd == 'discover-atera-endpoints':
        out = discover_atera_endpoints(g, force=bool(A.force), dry_run=A.dry_run)
    elif A.cmd == 'atera-data-apply':
        fnd = None
        if A.fail is None:
            try: fnd = json.loads(pathlib.Path(A.found_file).read_text() if A.found_file else (A.found or '[]'))
            except Exception as e: raise SystemExit('--found is not valid JSON: ' + str(e)[:80])
        if A.fail is None and A.found is None and not A.found_file and A.attachments is not None: fnd = None   # --attachments alone: the Passwords tab was not read
        out = atera_data_apply_cmd(g, A.instance, found=fnd, fail=A.fail, dry_run=A.dry_run, attachments=A.attachments)
    elif A.cmd == 'atera-data-sync':
        out = {'ok': True, 'dry_run': A.dry_run, 'clients': atera_data_sync(g, iid=(A.instance or None), dry_run=A.dry_run, fresh=A.fresh)}
    elif A.cmd == 'atera-verify':
        out = atera_verify(g, iid=A.instance or None, apply=A.apply, browser_file=A.browser_file or None, include_archived=A.archived)
    elif A.cmd == 'atera-data-queue':
        out = {'ok': True, 'dry_run': A.dry_run, 'queued': atera_data_auto_queue(g, dry_run=A.dry_run, force_hours=A.any_hour)}
    elif A.cmd == 'cynet-push-done':
        refuse_if_bestfit(g, A.instance, 'cynet-push-done')
        out = cynet_push_done_cmd(g, A.instance, machines=A.machine, fail=A.fail)
    elif A.cmd == 'cynet-finish':
        refuse_if_bestfit(g, A.instance, 'cynet-finish')
        out = cynet_finish_cmd(g, A.instance, apply=bool(A.apply))
    elif A.cmd == 'cynet-push':
        refuse_if_bestfit(g, A.instance, 'cynet-push')
        out = cynet_push_cmd(g, A.instance, A.mode)
    elif A.cmd == 'cynet-retrigger':
        if A.instance: refuse_if_bestfit(g, A.instance, 'cynet-retrigger')
        out = cynet_retrigger(g, iid=(A.instance or None), dry_run=A.dry_run)
    elif A.cmd == 'check-agents':
        out = check_viewed_agents(g, iid=(A.instance or None), dry_run=A.dry_run)
    elif A.cmd == 'backfill-auto-run':
        out = backfill_auto_run(g, dry_run=A.dry_run)
    elif A.cmd == 'sync-steps':
        out = sync_catalog_steps(g, iid=(A.instance or None), dry_run=A.dry_run)
    elif A.cmd == 'archive':
        def go():
            i = instance(g, A.instance)
            g.update('instances', i, {'Archived': True, 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
        with_retry(go); event(g, A.instance, '', 'archived'); out = {'ok': True, 'id': A.instance, 'archived': True}
    elif A.cmd == 'create-instance':
        cat = catalog(); t = cat['tracks'].get(A.track)
        if not t: raise SystemExit('unknown track; choose ' + ', '.join(cat['tracks']))
        base = re.sub(r'[^a-z0-9]+', '-', A.name.lower()).strip('-')[:50] or 'onboarding'
        iid = base + '-' + ''.join(random.choice(string.ascii_lowercase + string.digits) for _ in range(5)); ts = now()
        notes = (f'[{ts} {WHO}] Company / brand: {A.brand}' if A.brand != 'Alpha CIS' else '')
        notes = write_auto_run(notes, True, ts=ts)
        g.create('instances', {'Title': A.name[:200], 'OnbInstanceId': iid, 'Track': A.track, 'AteraCustomerId': A.atera, 'Notes': notes, 'Archived': False,
                               'CreatedByName': WHO, 'CreatedAtIso': ts, 'UpdatedByName': WHO, 'UpdatedAtIso': ts})
        custom = A.track == 'custom'
        reqs = []
        order = _catalog_ids(cat, None, A.track, {s['id']: {} for s in t['steps']})
        rank = {sid: n for n, sid in enumerate(order)}
        for n, s in enumerate(t['steps']):
            f = {'Title': s['title'], 'OnbInstanceId': iid, 'StepId': s['id'], 'Sort': rank.get(s['id'], s.get('sort', n)), 'Section': s['section'], 'StepGroup': s.get('group'),
                 'Tag': s['tag'], 'Auto': s.get('auto', ''), 'ApprovalRequired': bool(s.get('approval')), 'Approved': False, 'Status': 'todo', 'BotQueue': '',
                 'BotResult': '', 'Notes': '', 'IsCustom': custom,
                 'Detail': json.dumps({k: s.get(k) for k in ('guide', 'method', 'inputs', 'done', 'human')}) if custom else ''}
            reqs.append(f)
        for i in range(0, len(reqs), 20):
            body = {'requests': [{'id': str(k + 1), 'method': 'POST', 'url': g.lp('steps') + '/items', 'headers': {'Content-Type': 'application/json'},
                                  'body': {'fields': g.tf('steps', f)}} for k, f in enumerate(reqs[i:i + 20])]}
            bad = [r for r in g.req('POST', '/$batch', body).get('responses', []) if r.get('status', 500) >= 300]
            if bad: raise SystemExit(f'{len(bad)} step(s) failed: {json.dumps(bad[0])[:400]}')
        event(g, iid, '', f'created instance ({A.track})')
        out = {'ok': True, 'id': iid, 'steps': len(reqs), 'url': f'https://alphacisdev.github.io/onboarding-app/#{iid}'}
    print(json.dumps(out, indent=1, default=str))


if __name__ == '__main__':
    main()
