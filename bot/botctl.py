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
decision (requester + reason) is written to the step notes and the activity log.

Rules enforced here (the web app enforces the same):
  * Manual steps (every client email: nc-1.1, nc-1.2, nc-4.access, nc-4.1, and the old nc-4.9/nc-4.10) are never queued and never
    started by the bot, even if an old row still says BOT. list-queue skips them; set-status refuses to queue them.
  * A gate still applies (gate_required=true) only for held steps (purchases, report recipients, contact creation) and for requesters the
    policy does not cover. Such a step cannot be set to done/completed unless Approved is ticked on the row.
  * list-queue flags blocked steps (waiting_on lists earlier catalog steps that are not done, N/A, or a partial agent check). Do not start a blocked step.
  * Steps run in strict catalog / guide-section order on each track: a step is runnable only when every earlier step in
    that track's catalog (the order the guide lists them) is done, skipped/N-A, or a partial agent check (nc-4.2 or
    nc-3.agents only). The next section never starts until every step in the current section is complete under that rule.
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
                                            typed into "+ New client") to the new customer as its contact person, so Atera's own e-mail
                                            reaches them; a contact problem is noted but never undoes the customer. --dry-run only reports.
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
import argparse, datetime, json, os, pathlib, random, re, string, sys, time
import requests

GRAPH = 'https://graph.microsoft.com/v1.0'
WHO = 'Grok Bot'
STATUSES = ['todo', 'in_progress', 'needs_input', 'partial', 'done', 'skipped']
COMPLETE = ('done', 'skipped')  # N/A. A partial agent check (PARTIAL_OK_STEPS only) also counts as complete.
PARTIAL_OK_STEPS = ('nc-4.2', 'nc-3.agents')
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


def steps_of(g, iid): return sorted(g.items('steps', f'fields/OnbInstanceId eq {q(iid)}'), key=lambda s: (s.get('Sort') or 0, s.get('StepId') or ''))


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


def progress(st):   # N/A (skipped) left out of the percentage. A partial step counts as half (clearer than 100% while still partial).
    tot = len(st); na = sum(1 for s in st if s.get('Status') == 'skipped')
    done = sum(1 for s in st if s.get('Status') == 'done')
    partial = sum(1 for s in st if s.get('Status') == 'partial')
    app = tot - na
    units = done + 0.5 * partial
    return {'total': tot, 'applicable': app, 'done': done, 'partial': partial, 'na': na,
            'complete': done + na + partial, 'percent': round(100 * units / app) if app else 0}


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


def checklist_def(d):
    items = (d or {}).get('checklist') or []
    if not isinstance(items, list):
        return []
    return [it for it in items if isinstance(it, dict) and it.get('id') and it.get('label')]


def checklist_state_map(s):
    ch = parse_detail_obj(s).get('checklist') or {}
    return ch if isinstance(ch, dict) else {}


def checklist_open_items(d, s):
    st = checklist_state_map(s)
    return [it for it in checklist_def(d) if st.get(it['id']) not in ('done', 'skipped')]


def checklist_info(d, s):
    items = checklist_def(d)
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
    'nc-2.1', 'nc-1.3', 'nc-1.4', 'nc-3.handoff', 'nc-3.6',
    'nc-2.invoice', 'nc-2.5',
    'nc-4.1', 'nc-4.2', 'nc-4.12',
    'nc-3.1', 'nc-3.2', 'nc-3.3', 'nc-3.agents',
    'nc-4.inventory', 'nc-4.network', 'nc-4.docs',
    'nc-5.1', 'nc-5.2', 'nc-5.3', 'nc-5.voip',
    'nc-6.reports',
]

# Must match NC_STAGES in app.js. A later section must not start until every step in earlier sections is complete.
NEW_CLIENT_STAGES = [
    ('intake', ('nc-1.1', 'nc-1.2', 'nc-4.access')),
    ('accounts', ('nc-2.1', 'nc-1.3', 'nc-1.4', 'nc-3.handoff', 'nc-3.6')),
    ('billing', ('nc-2.invoice', 'nc-2.5')),
    ('rollout', ('nc-4.1', 'nc-4.2', 'nc-4.12')),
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
    return st == 'partial' and sid in PARTIAL_OK_STEPS


def stage_index(sid):
    for i, (_name, ids) in enumerate(NEW_CLIENT_STAGES):
        if sid in ids:
            return i
    return None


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


def waiting_on(cat, leg, track, d, rows, sid=None):
    """Earlier steps in catalog / section order that are not complete (done, N/A, or a partial agent check).
    depends is informational and is not used for gating. rows: StepId -> row for the same instance.
    Missing catalog steps (not on this onboarding) are ignored. A later section waits on any incomplete
    step in an earlier section."""
    sid = sid or (d or {}).get('id')
    if not sid:
        return []
    order = ordered_step_ids(cat, leg, track, rows)
    earlier = []
    if sid in order:
        earlier = [x for x in order[:order.index(sid)] if not status_complete(x, row=rows.get(x))]
    for x in earlier_section_incomplete(sid, rows, track):
        if x not in earlier:
            earlier.append(x)
    return earlier


def next_open_step(cat, leg, track, rows):
    """First step in catalog order that is not complete (done, N/A, or a partial agent check), or None."""
    for sid in ordered_step_ids(cat, leg, track, rows):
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


def atera_info(i):
    """The app keeps the Atera link state in AteraCustomerId: a numeric id, or a marker while a New customer request is open."""
    a = (i.get('AteraCustomerId') or '').strip()
    if a == AT_PENDING: return None, 'pending'
    if a == AT_REVIEW: return None, 'needs_review'
    if a == AT_ERROR: return None, 'error'
    if a == AT_INPUT: return None, 'needs_input'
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


def process_customer_requests(g, dry_run=False, max_creates=5):
    sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent)); import atera_write as W
    results, creates = [], 0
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
        argv = ['--tool-request', iid, '--approved-by', who, 'customer-create', '--name', name] + (['--domain', domain] if domain else [])
        code, dry = _helper(argv)
        dups = ((dry.get('checks') or {}).get('duplicate_customer') or {}).get('matches') or []
        if dups:
            lst = '; '.join(f"#{d.get('CustomerID')} {d.get('CustomerName')} ({', '.join(d.get('match') or [])})" for d in dups)
            r['duplicates'] = dups
            finish(AT_REVIEW, f'Duplicate in Atera, so nothing was created or changed. Possible match: {lst}. If it is the same customer, link it in the app; otherwise archive this request.', 'needs_review: duplicate'); continue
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
            finish(AT_REVIEW if dup2 else AT_ERROR, 'Atera customer not created: ' + '; '.join(probs)[:400], 'needs_review: duplicate' if dup2 else 'error: ' + '; '.join(probs)[:200]); continue
        if len(new) != 1:
            finish(AT_REVIEW, f'The Atera create call was accepted but the new customer could not be confirmed ({len(new)} matches by name). Check Atera before doing anything else. Nothing else was changed.', 'needs_review: could not confirm id'); continue
        cid = new[0]['CustomerID']
        try: _, cur = W.http('GET', f'/customers/{cid}')   # verify with a GET
        except Exception as e: cur = {'err': str(e)[:100]}
        if W.norm(cur.get('CustomerName')) != W.norm(name):
            finish(AT_REVIEW, f'Created Atera customer #{cid} but the check read back a different name. Check Atera. Nothing else was changed.', 'needs_review: verify failed'); continue
        r['atera_customer_id'] = cid
        contact = add_request_contact(iid, cid, req.get('Contact'), who, _helper)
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
    if man:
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
BRAND_RE = re.compile(r'Company / brand:\s*(Alpha CIS|Best Fit IT)\b', re.I)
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
        if iid and iid not in insts: raise SystemExit(f'no instance {iid}')
        if allrows is None:
            allrows = {}
            for r in g.items('steps'): allrows.setdefault(r.get('OnbInstanceId'), {})[r.get('StepId')] = r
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
    queued, held, skipped, brand_all = [], [], [], []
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
            _maybe_queue_bot_step(g, cat, leg, i, rows[sid], sid, who, dry_run, queued, held)
    res = {'ok': True, 'dry_run': dry_run, 'queued': queued, 'needs_input': held, 'skipped_instances': skipped}
    if brand_all: res['brand_na'] = brand_all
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
    cynet_rows, cynet_why = cynet_group_hosts(name) if name else (None, 'no_atera_name')
    # Fall back to the count-only hook when the host list helper is missing (tests stub this).
    if cynet_why in ('cynet_hosts_not_implemented', 'cynet_api_missing', 'cynet_error'):
        cynet_n, count_why = cynet_endpoint_count(name) if name else (None, cynet_why)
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
        rows = {s.get('StepId'): s for s in steps_of(g, inst)}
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
    sp.add_parser('archive').add_argument('instance')
    sp.add_parser('policy-check').add_argument('email')
    a = sp.add_parser('ticket-sync'); a.add_argument('instance', nargs='?', default=''); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('auto-queue'); a.add_argument('--dry-run', action='store_true')
    a = sp.add_parser('process-customer-requests'); a.add_argument('--dry-run', action='store_true'); a.add_argument('--max', type=int, default=5)
    a = sp.add_parser('watch-customer-requests'); a.add_argument('--every', type=int, default=60); a.add_argument('--max', type=int, default=5)
    a.add_argument('--dry-run', action='store_true'); a.add_argument('--rounds', type=int, default=0, help=argparse.SUPPRESS)
    sp.add_parser('catalog-info').add_argument('--track', default='new-client')
    a = sp.add_parser('find-it-document'); a.add_argument('instance'); a.add_argument('--dest', default='')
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
        out = []
        for s in g.items('steps', flt):
            i = insts.get(s.get('OnbInstanceId'))
            if not i or i.get('Archived'): continue
            d = detail(cat, i.get('Track'), s, leg); man = is_manual(s, d)
            if man:   # never hand a manual step (client email, physical work) to the bot, whatever the old row says
                print(f"skipped manual step {s.get('StepId')} in {i['OnbInstanceId']}: a person does this one. Unqueue it in the app.", file=sys.stderr); continue
            wait = waiting_on(cat, leg, i.get('Track'), d, allrows.get(i['OnbInstanceId'], {}), s.get('StepId'))
            gi = gate_info(g, i, s, d, man, cat); gate = gi['gate']
            ck = checklist_info(d, s)
            row = dict(slim(s), instance=i['OnbInstanceId'], instance_name=i.get('Title'), track=i.get('Track'), atera_customer_id=atera_info(i)[0], atera_status=atera_info(i)[1],
                            instance_notes=i.get('Notes'), method=d.get('method', []), inputs=d.get('inputs', []), done=d.get('done', ''), human=d.get('human', ''),
                            blocked=bool(wait), waiting_on=wait, gate_required=gate, hold=gi['hold'], gate_label=d.get('gate_label', '') if gate else '',
                            requester=gi['requester'], auto_policy=gi['auto_policy'],   # auto_policy non-empty = no approval needed (record it as approved_by)
                            approved_ok=(not gate) or bool(s.get('Approved')))
            if ck:
                row['checklist'] = ck['items']
                row['checklist_open'] = ck['open']
            out.append(row)
        out.sort(key=lambda x: (x['instance'], x.get('UpdatedAtIso') or ''))
    elif A.cmd == 'list-instances':
        st = g.items('steps'); out = []
        for i in g.items('instances'):
            if i.get('Archived') and not A.archived: continue
            mine = [s for s in st if s.get('OnbInstanceId') == i['OnbInstanceId']]
            out.append({'id': i['OnbInstanceId'], 'name': i.get('Title'), 'track': i.get('Track'), 'atera_customer_id': atera_info(i)[0], 'atera_status': atera_info(i)[1],
                        'archived': bool(i.get('Archived')), 'auto_run': auto_run_enabled(i), 'progress': progress(mine), 'queued': sum(1 for s in mine if s.get('BotQueue') == 'queued')})
    elif A.cmd == 'show':
        i = instance(g, A.instance); st = steps_of(g, A.instance); cat = catalog(); leg = legacy_catalog(); rows = {s.get('StepId'): s for s in st}
        legmap = {x['id']: x.get('merged_into') for x in leg.get('tracks', {}).get(i.get('Track'), {}).get('steps', [])}
        steps = []
        for s in st:
            d, src = find_def(cat, leg, i.get('Track'), s.get('StepId')); d = detail(cat, i.get('Track'), s, leg) if s.get('IsCustom') else d
            man = is_manual(s, d) if not s.get('IsCustom') else s.get('Tag') not in BOT_TAGS
            gi = gate_info(g, i, s, d, man, cat); gate = gi['gate']
            rec = dict(slim(s), manual=man, gate_required=gate, hold=gi['hold'], requester=gi['requester'], auto_policy=gi['auto_policy'], gate_label=d.get('gate_label', '') if gate else '', depends=d.get('depends', []), waiting_on=waiting_on(cat, leg, i.get('Track'), d, rows, s.get('StepId')),
                              definition=src, new_id=(legmap.get(s.get('StepId')) if src == 'legacy' else None))
            ck = checklist_info(d, s)
            if ck:
                rec['checklist'] = ck['items']
                rec['checklist_open'] = ck['open']
            det = parse_detail_obj(s)
            if det.get('machines') is not None:
                rec['machines'] = det.get('machines') or []
                rec['checked_at'] = det.get('checked_at')
            steps.append(rec)
        out = {'id': i['OnbInstanceId'], 'name': i.get('Title'), 'track': i.get('Track'), 'atera_customer_id': atera_info(i)[0], 'atera_status': atera_info(i)[1], 'notes': i.get('Notes'),
               'archived': bool(i.get('Archived')), 'auto_run': auto_run_enabled(i), 'progress': progress(st), 'steps': steps}
    elif A.cmd == 'set-status':
        if not (A.status or A.queue or A.result is not None or A.result_file): raise SystemExit('nothing to set')
        res = pathlib.Path(A.result_file).read_text() if A.result_file else A.result

        def go():
            s = step(g, A.instance, A.step); f = {'UpdatedByName': WHO, 'UpdatedAtIso': now()}
            i = instance(g, A.instance); d = detail(catalog(), i.get('Track'), s, legacy_catalog()); man = is_manual(s, d)
            if man and A.queue in ('queued', 'running'):
                raise SystemExit(f"refused: {A.step} is a manual step (a person does it; all client emails are sent by hand). The bot never queues or starts it.")
            if A.status == 'partial' and A.step not in PARTIAL_OK_STEPS:
                raise SystemExit(f"refused: only nc-4.2 and nc-3.agents may be marked partial (a partial agent check counts as complete). Use done or skipped (N/A).")
            gi = gate_info(g, i, s, d, man, catalog()); gated = gi['gate'] and not s.get('Approved')
            if A.status == 'done':
                open_ck = checklist_open_items(d, s)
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
            if gi['gated'] and not gi['gate'] and not s.get('Approved') and (A.queue in ('running', 'completed') or A.status == 'done') and 'auto-policy: no approval needed' not in (s.get('Notes') or ''):
                msg = f"auto-policy: no approval needed for {A.step}; requester {gi['auto_policy']}. Duplicate checks and the other safety rules still apply."
                f['Notes'] = ((s.get('Notes') or '') + '\n' + f'[{now()} {WHO}] {msg}').strip(); f['_policy_event'] = msg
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
    elif A.cmd == 'checklist':
        def go():
            i = instance(g, A.instance)
            s = step(g, A.instance, A.step)
            d = detail(catalog(), i.get('Track'), s, legacy_catalog())
            items = checklist_def(d)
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
    elif A.cmd == 'process-customer-requests':
        out = process_customer_requests(g, dry_run=A.dry_run, max_creates=A.max)
    elif A.cmd == 'find-it-document':
        out = find_it_document_cmd(g, A.instance, dest=A.dest)
    elif A.cmd == 'agent-rollout':
        apply = bool(getattr(A, 'apply_status', False))
        out = agent_rollout_cmd(g, A.instance, which=A.step, write_detail=bool(getattr(A, 'write_detail', False)) or apply, apply_status=apply)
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
