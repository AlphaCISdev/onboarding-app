"""Cynet removed from the tool (Allen, Dec 16 2026). Offline: fake Graph, stubbed Atera, no network, no secrets.
Checks that old Cynet step rows are ignored (not deleted), nothing waits on them, ticket sync ignores them, the watcher /
auto-queue / discovery never do Cynet work, and the old Cynet commands refuse.
Run: python3 tests/test_cynet_removed.py [REPO_DIR]"""
import importlib.util, json, sys, io, contextlib, pathlib, os, tempfile, re
os.environ['ONB_TICKET_MAP'] = tempfile.mkdtemp() + '/ticket-map.json'; os.environ['ONB_ATERA_TICKETS'] = 'off'
os.environ['ONB_ATERA_AGENT_CACHE'] = tempfile.mkdtemp() + '/ac.json'; os.environ['ONB_DISCOVERY_STATE'] = tempfile.mkdtemp() + '/disc.json'
os.environ['ONB_ATERA_CONTACTS_CACHE'] = tempfile.mkdtemp() + '/cc.json'   # never touch the real Atera contacts cache
ROOT = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else pathlib.Path(__file__).resolve().parent.parent
spec = importlib.util.spec_from_file_location('botctl', ROOT / 'bot' / 'botctl.py'); B = importlib.util.module_from_spec(spec); spec.loader.exec_module(B)
fails = []
def check(n, c, x=''): print(('PASS ' if c else 'FAIL ') + n, x if not c else ''); (not c) and fails.append(n)

class G:
    db = {'instances': [], 'steps': [], 'events': []}
    def resolve(self): return {}
    def items(self, kind, flt=None):
        rows = self.db[kind]
        if not flt: return [dict(r) for r in rows]
        m = re.findall(r"fields/(\w+) eq '([^']*)'", flt); ors = ' or ' in flt
        def ok(r): res = [str(r.get(k)) == v for k, v in m]; return any(res) if ors else all(res)
        return [dict(r) for r in rows if ok(r)]
    def create(self, kind, f): self.db[kind].append(dict(f, _id=str(len(self.db[kind])), _etag='1'))
    def update(self, kind, item, f):
        for r in self.db[kind]:
            if r.get('_id') == item.get('_id'): r.update(f)
        item.update(f)
    def delete(self, kind, item): raise AssertionError('no deletes')
B.Graph = lambda: G(); g = G()
CY = []
def no_cynet(*a, **k): CY.append(a); raise AssertionError('Cynet must not be called')
for fn in ('cynet_group_hosts', 'cynet_endpoint_count', 'cynet_manual_sync', 'cynet_retrigger', 'publish_cynet_settings', 'cynet_publish_script_flag', 'cynet_next_step'):
    if hasattr(B, fn): setattr(B, fn, no_cynet)
AGENTS = [{'machine': 'PC-1', 'online': True}, {'machine': 'PC-2', 'online': False}]
B.atera = lambda: type('FA', (), {'cmd_customer': lambda self, cid: {'customer': {'CustomerID': int(cid), 'CustomerName': 'Client A'}, 'agent_count': 2, 'online': 1,
    'agents': [{'MachineName': 'PC-1', 'Online': True}, {'MachineName': 'PC-2', 'Online': False}]}, 'paged': lambda self, p: []})()
B.atera_agents_cached = lambda cid, fresh=False: (2, ['PC-1', 'PC-2'])

RET = ['nc-3.1', 'nc-3.2', 'nc-3.3', 'nc-3.agents']
cat = B.catalog()
def add(iid, track='new-client'):
    g.db['instances'].append({'_id': 'i' + iid, '_etag': '1', 'OnbInstanceId': iid, 'Title': 'Client A', 'Track': track, 'AteraCustomerId': '250',
                              'Notes': '[2026-12-05T10:00:00Z Allen] Customer details\nMachines supported: 2\n[2026-12-11T16:16:35Z Grok Bot] Cynet group name: Client A (approved by Allen)', 'Archived': False,
                              '_created_by_email': 'allen@alphacis.com'})
    steps = cat['tracks'][track]['steps']
    for n, s in enumerate(steps):
        g.db['steps'].append({'_id': iid + s['id'], '_etag': '1', 'OnbInstanceId': iid, 'StepId': s['id'], 'Title': s['title'], 'Sort': n, 'Section': s.get('section'), 'Tag': s['tag'],
            'Auto': s.get('auto'), 'ApprovalRequired': bool(s.get('approval')), 'Approved': False, 'Status': 'todo', 'BotQueue': '', 'Notes': '', 'IsCustom': False})
    if track == 'new-client':   # old Cynet rows, as they exist in SharePoint today (left in place)
        for sid, st in zip(RET, ['done', 'todo', 'todo', 'partial']):
            g.db['steps'].append({'_id': iid + sid, '_etag': '1', 'OnbInstanceId': iid, 'StepId': sid, 'Title': 'Cynet ' + sid, 'Sort': 15, 'Tag': 'BOT', 'Status': st,
                                  'BotQueue': 'queued' if sid == 'nc-3.3' else '', 'Notes': '', 'IsCustom': False})
def row(iid, sid): return next(r for r in g.db['steps'] if r['OnbInstanceId'] == iid and r['StepId'] == sid)
def run(*a):
    sys.argv = ['botctl'] + list(a); o, e = io.StringIO(), io.StringIO(); code = 0
    with contextlib.redirect_stdout(o), contextlib.redirect_stderr(e):
        try: B.main()
        except SystemExit as x: code = x.code if isinstance(x.code, int) else (0 if x.code is None else 1)
    return code, o.getvalue(), e.getvalue()

nc = cat['tracks']['new-client']
check('catalog: no Cynet step in new-client', not any(s in [x['id'] for x in nc['steps']] for s in RET))
check('catalog: no Cynet text anywhere', 'cynet' not in json.dumps(cat).lower())
check('legacy catalog: no Cynet text', 'cynet' not in json.dumps(B.legacy_catalog()).lower())
check('bot guide order / stages: no Cynet step', not any(s in B.NEW_CLIENT_GUIDE_ORDER for s in RET) and not any(s in ids for _, ids in B.NEW_CLIENT_STAGES for s in RET))
for f in ('app.js', 'index.html', 'styles.css'):
    txt = (ROOT / f).read_text()
    hits = [l for l in txt.splitlines() if 'cynet' in l.lower() and 'RETIRED' not in l and 'removed from the tool' not in l]
    check(f'{f}: no Cynet text besides the retired-step filter', not hits, hits[:3])

add('c-1')
# everything except reports done; Cynet rows still open
for s in nc['steps']:
    if s['id'] != 'nc-6.reports': row('c-1', s['id']).update(Status='done')
row('c-1', 'nc-4.2')['Status'] = 'done'
c, o, e = run('show', 'c-1'); j = json.loads(o)
shown = [s['StepId'] for s in j['steps']]
check('show: old Cynet rows hidden', not any(s in shown for s in RET), shown)
check('show: 23 steps counted', j['progress']['total'] == 23, j['progress'])
rows = {s['StepId']: s for s in B.steps_of(g, 'c-1')}
w = B.waiting_on(cat, B.legacy_catalog(), 'new-client', {}, rows, 'nc-6.reports', inst=g.db['instances'][0])
check('nc-6.reports does not wait on open Cynet rows', not any(x in w for x in RET), w)
check('assessment does not wait on the old Cynet stage', not any(x in B.earlier_section_incomplete('nc-4.inventory', rows, 'new-client') for x in RET))
check('next_open_step is nc-6.reports, never a Cynet row', B.next_open_step(cat, B.legacy_catalog(), 'new-client', rows) == 'nc-6.reports')
tr = B.ticket_rows(cat, B.legacy_catalog(), g.db['instances'][0], rows)
check('ticket rows exclude Cynet steps', len(tr) == 23 and not any(r['sid'] in RET for r in tr))
c, o, e = run('list-queue', '--all'); lq = json.loads(o)
check('list-queue never lists a queued old Cynet step', not any(x['StepId'] in RET for x in lq))
c, o, e = run('list-instances'); li = json.loads(o)
check('list-instances progress ignores Cynet rows', li[0]['progress']['total'] == 23, li)

before = json.dumps(g.db, sort_keys=True)
for cmd in (['cynet-finish', 'c-1', '--apply'], ['cynet-targets', 'c-1'], ['cynet-manual-sync'], ['cynet-push-done', 'c-1'], ['cynet-push', 'c-1', 'on'],
            ['cynet-retrigger'], ['cynet-group-name', 'c-1'], ['existing-record', 'c-1', '--system', 'cynet'], ['set-status', 'c-1', 'nc-3.3', '--status', 'done']):
    sys.argv = ['botctl'] + cmd; msg = ''
    with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
        try: B.main(); code = 0
        except SystemExit as x: code, msg = 1, str(x.code)
    check('refused: ' + ' '.join(cmd), code != 0 and 'removed from the onboarding tool' in msg, msg)
check('refused commands changed nothing', json.dumps(g.db, sort_keys=True) == before)

c, o, e = run('auto-queue'); aq = json.loads(o)
check('auto-queue runs and reports no Cynet section', c == 0 and 'cynet' not in o.lower(), o[:300])
check('auto-queue queues nc-6.reports? (held step) without touching Cynet rows', row('c-1', 'nc-3.3')['Status'] == 'todo' and row('c-1', 'nc-3.agents')['Status'] == 'partial')
c, o, e = run('agent-rollout', 'c-1', '--write-detail')
check('agent-rollout reads Atera only (no Cynet call)', c == 0 and not CY, (c, e[:200]))
det = json.loads(row('c-1', 'nc-4.2').get('Detail') or '{}')
check('machine list stored on nc-4.2 has no Cynet field', det.get('machines') and all('cynet' not in m and m.get('missing') != 'cynet' for m in det['machines']), det)
check('old nc-3.agents row detail untouched', not row('c-1', 'nc-3.agents').get('Detail'))
c, o, e = run('discover-atera-endpoints', '--force')
check('hourly discovery runs without Cynet continuation', c == 0 and not CY and 'cynet' not in o.lower(), o[:300])
check('old Cynet rows still exist (nothing deleted)', all(any(r['StepId'] == s and r['OnbInstanceId'] == 'c-1' for r in g.db['steps']) for s in RET))
print('FAILED: ' + ', '.join(fails) if fails else 'ALL PASS'); sys.exit(1 if fails else 0)
