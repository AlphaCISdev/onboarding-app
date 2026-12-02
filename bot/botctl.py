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

Rules enforced here (the web app enforces the same):
  * Manual steps (every client email: nc-1.1, nc-1.2, nc-4.access, nc-4.1, and the old nc-4.9/nc-4.10) are never queued and never
    started by the bot, even if an old row still says BOT. list-queue skips them; set-status refuses to queue them.
  * A gated step (Atera create/edit, Cynet site, agent push, billing, purchases, report recipients) cannot be set to done/completed
    unless Approved is ticked on the row. Allen's yes in chat is still required before the change itself.
  * list-queue flags blocked steps (waiting_on lists the steps they depend on). Do not start a blocked step.

Commands:
  health
  list-queue [--all]                       queued bot steps (--all adds running); manual steps are skipped, blocked ones flagged
  list-instances [--archived]
  show INSTANCE_ID
  set-status INSTANCE_ID STEP_ID [--status todo|in_progress|needs_input|done|skipped]
             [--queue queued|running|completed|failed|none] [--result TEXT | --result-file PATH]
  note INSTANCE_ID STEP_ID|- TEXT           append a timestamped note ("-" = instance notes)
  create-instance --name NAME --track new-client|new-employee|software-setup|custom [--atera ID]
  catalog-info [--track new-client]        offline: step list (owner, manual, gate, depends) and the old-id -> new-id map; needs no env vars
Output is JSON. Requires: pip install requests
"""
import argparse, datetime, json, os, pathlib, random, re, string, sys, time
import requests

GRAPH = 'https://graph.microsoft.com/v1.0'
WHO = 'Grok Bot'
STATUSES = ['todo', 'in_progress', 'needs_input', 'done', 'skipped']
QSTATES = ['queued', 'running', 'completed', 'failed']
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
        return [dict(self.back(kind, i['fields']), _id=i['id'], _etag=i.get('eTag') or i['fields'].get('@odata.etag')) for i in self.all(self.lp(kind) + '/items' + q)]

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


def progress(st):   # N/A (skipped) steps are left out of the percentage, like the web app
    tot = len(st); na = sum(1 for s in st if s.get('Status') == 'skipped'); done = sum(1 for s in st if s.get('Status') == 'done')
    app = tot - na
    return {'total': tot, 'applicable': app, 'done': done, 'na': na, 'complete': done + na, 'percent': round(100 * done / app) if app else 0}


def detail(cat, track, s, leg=None):
    if s.get('IsCustom') and s.get('Detail'):
        try: return json.loads(s['Detail'])
        except Exception: return {}
    return find_def(cat, leg, track, s.get('StepId'))[0]


def is_manual(s, d):
    """True for steps a person must do (all client emails): catalog says manual_only/lock_tag, or the effective tag is not a bot tag."""
    if d.get('manual_only'): return True
    tag = d['tag'] if d.get('lock_tag') and d.get('tag') else s.get('Tag')
    return tag not in BOT_TAGS


def needs_gate(s, d, manual): return (not manual) and bool(s.get('ApprovalRequired') or d.get('approval'))


def waiting_on(cat, leg, track, d, rows):
    """Dependencies of this step that are not done/skipped. rows: StepId -> row for the same instance."""
    out = []
    for dep in d.get('depends') or []:
        r = rows.get(dep)
        if r is not None: ok = r.get('Status') in ('done', 'skipped')
        else:
            dd, _ = find_def(cat, None, track, dep)
            ok = all(rows[m].get('Status') in ('done', 'skipped') for m in dd.get('merged_from', []) if m in rows)   # no row and no replaced rows -> ignore
        if not ok: out.append(dep)
    return out


def slim(s): return {k: s.get(k) for k in ('StepId', 'Title', 'Section', 'StepGroup', 'Tag', 'Auto', 'Status', 'BotQueue', 'ApprovalRequired', 'Approved', 'ApprovedBy', 'BotResult', 'Notes', 'UpdatedByName', 'UpdatedAtIso')}


def catalog_info(cat, leg, track):
    t = cat['tracks'].get(track)
    if not t: raise SystemExit('unknown track; choose ' + ', '.join(cat['tracks']))
    steps = []
    for s in t['steps']:
        man = is_manual({'Tag': s.get('tag')}, s)
        steps.append({'id': s['id'], 'title': s['title'], 'owner': 'Team' if man else ('Grokbot + client' if s.get('tag') == 'BOT+CLIENT' else 'Grokbot'),
                      'manual': man, 'gate': needs_gate({}, s, man), 'gate_label': s.get('gate_label', ''), 'auto': s.get('auto'),
                      'depends': s.get('depends', []), 'merged_from': s.get('merged_from', [])})
    old = {x['id']: x.get('merged_into') for x in ((leg or {}).get('tracks', {}).get(track, {}).get('steps', []))}
    for s in t['steps']:
        for m in s.get('merged_from', []): old.setdefault(m, s['id'])
    return {'track': track, 'count': len(steps), 'steps': steps, 'legacy_map': old}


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
    a = sp.add_parser('note'); a.add_argument('instance'); a.add_argument('step'); a.add_argument('text')
    a = sp.add_parser('create-instance'); a.add_argument('--name', required=True); a.add_argument('--track', required=True); a.add_argument('--atera', default='')
    sp.add_parser('catalog-info').add_argument('--track', default='new-client')
    A = ap.parse_args(); out = None
    if A.cmd == 'catalog-info':   # offline: no SharePoint, no env vars
        print(json.dumps(catalog_info(catalog(), legacy_catalog(), A.track), indent=1)); return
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
            wait = waiting_on(cat, leg, i.get('Track'), d, allrows.get(i['OnbInstanceId'], {}))
            gate = needs_gate(s, d, man)
            out.append(dict(slim(s), instance=i['OnbInstanceId'], instance_name=i.get('Title'), track=i.get('Track'), atera_customer_id=i.get('AteraCustomerId'),
                            instance_notes=i.get('Notes'), method=d.get('method', []), inputs=d.get('inputs', []), done=d.get('done', ''), human=d.get('human', ''),
                            blocked=bool(wait), waiting_on=wait, gate_required=gate, gate_label=d.get('gate_label', '') if gate else '',
                            approved_ok=(not gate) or bool(s.get('Approved'))))
        out.sort(key=lambda x: (x['instance'], x.get('UpdatedAtIso') or ''))
    elif A.cmd == 'list-instances':
        st = g.items('steps'); out = []
        for i in g.items('instances'):
            if i.get('Archived') and not A.archived: continue
            mine = [s for s in st if s.get('OnbInstanceId') == i['OnbInstanceId']]
            out.append({'id': i['OnbInstanceId'], 'name': i.get('Title'), 'track': i.get('Track'), 'atera_customer_id': i.get('AteraCustomerId'),
                        'archived': bool(i.get('Archived')), 'progress': progress(mine), 'queued': sum(1 for s in mine if s.get('BotQueue') == 'queued')})
    elif A.cmd == 'show':
        i = instance(g, A.instance); st = steps_of(g, A.instance); cat = catalog(); leg = legacy_catalog(); rows = {s.get('StepId'): s for s in st}
        legmap = {x['id']: x.get('merged_into') for x in leg.get('tracks', {}).get(i.get('Track'), {}).get('steps', [])}
        steps = []
        for s in st:
            d, src = find_def(cat, leg, i.get('Track'), s.get('StepId')); d = detail(cat, i.get('Track'), s, leg) if s.get('IsCustom') else d
            man = is_manual(s, d) if not s.get('IsCustom') else s.get('Tag') not in BOT_TAGS
            gate = needs_gate(s, d, man)
            steps.append(dict(slim(s), manual=man, gate_required=gate, gate_label=d.get('gate_label', '') if gate else '', waiting_on=waiting_on(cat, leg, i.get('Track'), d, rows),
                              definition=src, new_id=(legmap.get(s.get('StepId')) if src == 'legacy' else None)))
        out = {'id': i['OnbInstanceId'], 'name': i.get('Title'), 'track': i.get('Track'), 'atera_customer_id': i.get('AteraCustomerId'), 'notes': i.get('Notes'),
               'progress': progress(st), 'steps': steps}
    elif A.cmd == 'set-status':
        if not (A.status or A.queue or A.result is not None or A.result_file): raise SystemExit('nothing to set')
        res = pathlib.Path(A.result_file).read_text() if A.result_file else A.result

        def go():
            s = step(g, A.instance, A.step); f = {'UpdatedByName': WHO, 'UpdatedAtIso': now()}
            i = instance(g, A.instance); d = detail(catalog(), i.get('Track'), s, legacy_catalog()); man = is_manual(s, d)
            if man and A.queue in ('queued', 'running'):
                raise SystemExit(f"refused: {A.step} is a manual step (a person does it; all client emails are sent by hand). The bot never queues or starts it.")
            gated = needs_gate(s, d, man) and not s.get('Approved')
            if gated and (A.status == 'done' or A.queue == 'completed'):
                raise SystemExit(f"refused: {A.step} is approval-gated and the approval is not ticked in the app. Set needs_input and ask; Allen's yes in chat is also required.")
            if A.status: f.update(Status=A.status, StatusBy=WHO, StatusAtIso=now())
            if A.queue: f['BotQueue'] = '' if A.queue == 'none' else A.queue
            if res is not None: f['BotResult'] = res[:60000]
            g.update('steps', s, f); return f
        f = with_retry(go)
        event(g, A.instance, A.step, ', '.join(x for x in (f"status → {A.status}" if A.status else '', f"bot {A.queue}" if A.queue else '', 'result updated' if res is not None else '') if x))
        out = {'ok': True, 'set': {k: v for k, v in f.items() if k != 'BotResult'}}
    elif A.cmd == 'note':
        stamp = f"[{now()} {WHO}] {A.text}"

        def go():
            if A.step == '-':
                i = instance(g, A.instance); g.update('instances', i, {'Notes': ((i.get('Notes') or '') + '\n' + stamp).strip(), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
            else:
                s = step(g, A.instance, A.step); g.update('steps', s, {'Notes': ((s.get('Notes') or '') + '\n' + stamp).strip(), 'UpdatedByName': WHO, 'UpdatedAtIso': now()})
        with_retry(go); event(g, A.instance, '' if A.step == '-' else A.step, 'notes updated'); out = {'ok': True}
    elif A.cmd == 'create-instance':
        cat = catalog(); t = cat['tracks'].get(A.track)
        if not t: raise SystemExit('unknown track; choose ' + ', '.join(cat['tracks']))
        base = re.sub(r'[^a-z0-9]+', '-', A.name.lower()).strip('-')[:50] or 'onboarding'
        iid = base + '-' + ''.join(random.choice(string.ascii_lowercase + string.digits) for _ in range(5)); ts = now()
        g.create('instances', {'Title': A.name[:200], 'OnbInstanceId': iid, 'Track': A.track, 'AteraCustomerId': A.atera, 'Notes': '', 'Archived': False,
                               'CreatedByName': WHO, 'CreatedAtIso': ts, 'UpdatedByName': WHO, 'UpdatedAtIso': ts})
        custom = A.track == 'custom'
        reqs = []
        for n, s in enumerate(t['steps']):
            f = {'Title': s['title'], 'OnbInstanceId': iid, 'StepId': s['id'], 'Sort': s.get('sort', n), 'Section': s['section'], 'StepGroup': s.get('group'),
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
