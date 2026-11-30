#!/usr/bin/env python3
"""botctl - Grok Bot's command line for the Alpha CIS onboarding lists in SharePoint (app-only Microsoft Graph).

Env vars (never commit these):
  ONB_TENANT_ID      Entra tenant (directory) ID
  ONB_CLIENT_ID      bot app registration (client) ID
  ONB_CLIENT_SECRET  bot client secret
  ONB_SITE_ID        SharePoint site id, e.g. "contoso.sharepoint.com,<guid>,<guid>"
  ONB_LISTS          optional "instances,steps,events" list names (default OnboardingInstances,OnboardingSteps,OnboardingEvents)
  ONB_CATALOG        optional path or URL of catalog.json (default ../catalog.json, then the live site)

Commands:
  health
  list-queue [--all]                       queued steps (--all adds running)
  list-instances [--archived]
  show INSTANCE_ID
  set-status INSTANCE_ID STEP_ID [--status todo|in_progress|needs_input|done|skipped]
             [--queue queued|running|completed|failed|none] [--result TEXT | --result-file PATH]
  note INSTANCE_ID STEP_ID|- TEXT           append a timestamped note ("-" = instance notes)
  create-instance --name NAME --track new-client|new-employee|software-setup|custom [--atera ID]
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


def progress(st):
    tot = len(st); comp = sum(1 for s in st if s.get('Status') in ('done', 'skipped'))
    return {'total': tot, 'complete': comp, 'percent': round(100 * comp / tot) if tot else 0}


def detail(cat, track, s):
    if s.get('IsCustom') and s.get('Detail'):
        try: return json.loads(s['Detail'])
        except Exception: return {}
    t = cat['tracks'].get(track, {})
    return next((x for x in t.get('steps', []) if x['id'] == s.get('StepId')), {})


def slim(s): return {k: s.get(k) for k in ('StepId', 'Title', 'Section', 'StepGroup', 'Tag', 'Auto', 'Status', 'BotQueue', 'ApprovalRequired', 'Approved', 'ApprovedBy', 'BotResult', 'Notes', 'UpdatedByName', 'UpdatedAtIso')}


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
    A = ap.parse_args(); g = Graph(); out = None

    if A.cmd == 'health':
        site = g.req('GET', f'/sites/{g.site}?$select=id,displayName,webUrl'); lists = g.resolve()
        out = {'ok': True, 'site': site.get('displayName'), 'webUrl': site.get('webUrl'), 'lists': {g.names[k]: v for k, v in lists.items()},
               'instances': len(g.items('instances'))}
    elif A.cmd == 'list-queue':
        cat = catalog(); sts = ['queued', 'running'] if A.all else ['queued']
        flt = ' or '.join(f'fields/BotQueue eq {q(x)}' for x in sts)
        insts = {i['OnbInstanceId']: i for i in g.items('instances')}
        out = []
        for s in g.items('steps', flt):
            i = insts.get(s.get('OnbInstanceId'))
            if not i or i.get('Archived'): continue
            d = detail(cat, i.get('Track'), s)
            out.append(dict(slim(s), instance=i['OnbInstanceId'], instance_name=i.get('Title'), track=i.get('Track'), atera_customer_id=i.get('AteraCustomerId'),
                            instance_notes=i.get('Notes'), method=d.get('method', []), inputs=d.get('inputs', []), done=d.get('done', ''), human=d.get('human', '')))
        out.sort(key=lambda x: (x['instance'], x.get('UpdatedAtIso') or ''))
    elif A.cmd == 'list-instances':
        st = g.items('steps'); out = []
        for i in g.items('instances'):
            if i.get('Archived') and not A.archived: continue
            mine = [s for s in st if s.get('OnbInstanceId') == i['OnbInstanceId']]
            out.append({'id': i['OnbInstanceId'], 'name': i.get('Title'), 'track': i.get('Track'), 'atera_customer_id': i.get('AteraCustomerId'),
                        'archived': bool(i.get('Archived')), 'progress': progress(mine), 'queued': sum(1 for s in mine if s.get('BotQueue') == 'queued')})
    elif A.cmd == 'show':
        i = instance(g, A.instance); st = steps_of(g, A.instance)
        out = {'id': i['OnbInstanceId'], 'name': i.get('Title'), 'track': i.get('Track'), 'atera_customer_id': i.get('AteraCustomerId'), 'notes': i.get('Notes'),
               'progress': progress(st), 'steps': [slim(s) for s in st]}
    elif A.cmd == 'set-status':
        if not (A.status or A.queue or A.result is not None or A.result_file): raise SystemExit('nothing to set')
        res = pathlib.Path(A.result_file).read_text() if A.result_file else A.result

        def go():
            s = step(g, A.instance, A.step); f = {'UpdatedByName': WHO, 'UpdatedAtIso': now()}
            if A.status: f.update(Status=A.status, StatusBy=WHO, StatusAtIso=now())
            if A.queue: f['BotQueue'] = '' if A.queue == 'none' else A.queue
            if res is not None: f['BotResult'] = res[:60000]
            if A.status == 'done' and s.get('ApprovalRequired') and not s.get('Approved'):
                print('warning: step requires human approval and is not approved', file=sys.stderr)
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
