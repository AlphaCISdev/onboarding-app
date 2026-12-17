"""atera-verify (Allen, Dec 16 2026): the tool answers its own checklist from Atera. Offline: fake SharePoint, fake Atera reads.
The real contacts cache is never touched (ONB_ATERA_CONTACTS_CACHE points at a temp file and atera-verify does not use the cache at all).
Run: python3 tests/test_atera_verify.py [REPO_DIR]"""
import importlib.util, json, os, pathlib, sys, tempfile, hashlib
ROOT = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else pathlib.Path(__file__).resolve().parent.parent
TMP = tempfile.mkdtemp()
REAL_CACHE = pathlib.Path('/workspace/onboarding/state/atera-contacts-cache.json')
real_before = hashlib.md5(REAL_CACHE.read_bytes()).hexdigest() if REAL_CACHE.exists() else None
os.environ['ONB_ATERA_CONTACTS_CACHE'] = str(pathlib.Path(TMP) / 'contacts-cache.json')
spec = importlib.util.spec_from_file_location('botctl', ROOT / 'bot' / 'botctl.py'); B = importlib.util.module_from_spec(spec); spec.loader.exec_module(B)
fails = []
def check(n, c, x=''):
    print(('PASS ' if c else 'FAIL ') + n, x if not c else ''); (not c) and fails.append(n)

class FakeG:
    def __init__(self, insts, steps):
        self.d = {'instances': insts, 'steps': steps, 'events': []}
    def items(self, kind, flt=None):
        rows = self.d[kind]
        if flt and 'OnbInstanceId eq' in flt:
            iid = flt.split("OnbInstanceId eq '")[1].split("'")[0]
            rows = [r for r in rows if r.get('OnbInstanceId') == iid]
            if 'StepId eq' in flt:
                sid = flt.split("StepId eq '")[1].split("'")[0]; rows = [r for r in rows if r.get('StepId') == sid]
        return [dict(r) for r in rows]
    def update(self, kind, row, patch):
        for r in self.d[kind]:
            if r is row or (r.get('OnbInstanceId') == row.get('OnbInstanceId') and r.get('StepId') == row.get('StepId') and kind == 'steps'):
                r.update(patch); return
        raise AssertionError('row not found')
    def create(self, kind, fields): self.d[kind].append(fields)

def mk(iid, name, cid, brand='Best Fit IT', notes_extra='', archived=False):
    return {'OnbInstanceId': iid, 'Title': name, 'Track': 'new-client', 'AteraCustomerId': str(cid), 'Archived': archived,
            'Notes': f'[2026-12-08T18:00:00Z Grok Bot] New customer request\nCompany / brand: {brand}\n{notes_extra}'}
def st(iid, sid, status='todo', detail=None, notes=None):
    return {'OnbInstanceId': iid, 'StepId': sid, 'Status': status, 'Detail': json.dumps(detail) if detail is not None else None, 'Notes': notes, 'Title': sid}

STEPS = ['nc-1.1', 'nc-1.3', 'nc-3.handoff', 'nc-3.data', 'nc-4.1', 'nc-4.2', 'nc-4.access', 'nc-4.network', 'nc-4.inventory', 'nc-4.12', 'nc-4.docs']
def rows_for(iid, **over):
    out = []
    for s in STEPS:
        o = over.get(s.replace('.', '_').replace('-', '_'), {})
        out.append(st(iid, s, **o))
    return out

insts = [
    mk('bf-a', 'Client A', 901, notes_extra='Machines supported: 2\n'),          # 2 agents, expected 2 -> nc-4.2 done; 1 contact
    mk('bf-b', 'Client B', 902, notes_extra='Machines supported: 5\n'),          # 2 agents, expected 5 -> partial
    mk('ac-c', 'Client C', 903, brand='Alpha CIS'),                               # no agents; handoff not done (must not be skipped)
    mk('bf-d', 'Client D', 904, notes_extra='Machines supported: 1\n'),          # person set nc-4.2 needs_input -> untouched; contacts N/A kept
    mk('bf-e', 'Client E', 999),                                                  # customer missing in Atera
]
steps = rows_for('bf-a') + rows_for('bf-b', nc_4_2={'status': 'partial'}) + rows_for('ac-c') + \
        rows_for('bf-d', nc_4_2={'status': 'needs_input'}, nc_3_data={'detail': {'checklist': {'contacts': 'skipped', 'pw-wifi': 'done'}}}) + rows_for('bf-e')
for r in steps:
    if r['StepId'] == 'nc-1.3' and r['OnbInstanceId'] == 'bf-b': r['Status'] = 'done'

ATERA = {
    '/customers': [{'CustomerID': c, 'CustomerName': n} for c, n in ((901, 'Client A'), (902, 'Client B'), (903, 'Client C'), (904, 'Client D'))],
    '/contacts': [{'CustomerID': 901, 'Archived': False}, {'CustomerID': 902, 'Archived': True}, {'CustomerID': 904, 'Archived': False}],
    '/agents': [{'CustomerID': 901}, {'CustomerID': 901}, {'CustomerID': 902}, {'CustomerID': 902}, {'CustomerID': 904}],
    '/tickets': [{'CustomerID': 903, 'TicketID': 5, 'TicketTitle': 'IT Information Document - Client C'}],
    '/knowledgebases': [
        # Client A: rich KB articles across categories
        {'KBID': 1001, 'CategoryName': 'Client A', 'SectionName': 'Documentation - Client A',
         'KBProduct': 'Client A – Client Overview',
         'KBContext': '# Client A – Client Overview\nInternal client overview compiled 2026-11-25 from Lexful export.\n| Field | Value |\n| Business type | CPA Firm |\n| Address | 100 Main St, Atlanta, GA |\n| Remote control preferences | Just Remote in |\n## Who’s Who summary\nTwo offices with 12 managed users and two MVP Lite seats.'},
        {'KBID': 1002, 'CategoryName': 'Client A', 'SectionName': 'Documentation - Client A',
         'KBProduct': 'Client A – Environment and contacts',
         'KBContext': '| Item | Detail |\n| Firewall | Meraki MX68 |\n| Security and backup | Duo, Todyl, Axcient |\n| Phones | TeamsTel direct routing |\n| Server location | AT&T Fiber with static IPs |'},
        {'KBID': 1003, 'CategoryName': 'Client A', 'SectionName': 'Documentation - Client A',
         'KBProduct': 'Client A – Backup, security, remote access, and vendors',
         'KBContext': '## Backup\n| Platform | Axcient |\n## Security (policy summary, no secrets)\n| Anti-virus | Todyl |\n## Vendors\n* Thomson Reuters'},
        {'KBID': 1004, 'CategoryName': 'Client A', 'SectionName': 'Documentation - Client A',
         'KBProduct': 'Client A – Applications, SharePoint, and file sharing',
         'KBContext': '## Applications\n* QuickBooks'},
        {'KBID': 1005, 'CategoryName': 'Client A', 'SectionName': 'Documentation - Client A',
         'KBProduct': 'Client A – Device inventory summary',
         'KBContext': '## Counts by type\n* WINDOWS_LAPTOP: 10'},
        {'KBID': 1006, 'CategoryName': 'Client A', 'SectionName': 'Documentation - Client A',
         'KBProduct': 'Client A – Documents and file index',
         'KBContext': 'Server Rack photo.jpg\nPatch Panel photo.jpg\nUPS battery backup.jpg'},
        {'KBID': 1007, 'CategoryName': 'Client A', 'SectionName': 'Documentation - Client A',
         'KBProduct': 'Client A – Tickets still open in Halo',
         'KBContext': 'These need a decision: verify backups and Avanan rollout. Also Server 2012 EOL replacement.'},
        # Client B: placeholders / TBD / empty article -> must NOT tick intake-business, readout-backup, etc.
        {'KBID': 2001, 'CategoryName': 'Client B', 'SectionName': 'Documentation - Client B',
         'KBProduct': 'Client B – Client Overview',
         'KBContext': 'Internal client overview compiled 2026-11-25 from Lexful export.\n| Business type | To confirm |\n| Address | TBD |\n| Remote control preferences | To confirm |\n## Who’s Who summary\nTo confirm'},
        {'KBID': 2002, 'CategoryName': 'Client B', 'SectionName': 'Documentation - Client B',
         'KBProduct': 'Client B – Empty Article',
         'KBContext': '   '},
        # Client C (Alpha CIS): stored under CLIENTS / Client C section
        {'KBID': 3001, 'CategoryName': 'CLIENTS', 'SectionName': 'Client C',
         'KBProduct': 'Client C – Client Overview',
         'KBContext': 'Business type: Law Firm\nAddress: 500 Oak Ave\nRemote control preferences: Splashtop'},
    ],
}
calls = []
def fetch(path):
    calls.append(path); return ATERA[path]

browser = pathlib.Path(TMP) / 'browser.json'
browser.write_text(json.dumps([
    {'atera_customer_id': 901, 'passwords': [{'name': 'Office Wi-Fi', 'username': '', 'password': 'SHOULD-NOT-BE-READ'}], 'attachments': 3, 'signed_out': False},
    {'atera_customer_id': 902, 'passwords': [], 'attachments': 0, 'signed_out': False},
    {'atera_customer_id': 903, 'passwords': [{'name': 'x', 'username': ''}], 'attachments': 1, 'signed_out': True},
]))

def status(g, iid, sid): return next(r for r in g.d['steps'] if r['OnbInstanceId'] == iid and r['StepId'] == sid)['Status']
def ck(g, iid, sid='nc-3.data'): return (json.loads(next(r for r in g.d['steps'] if r['OnbInstanceId'] == iid and r['StepId'] == sid)['Detail'] or '{}').get('checklist') or {})

# dry run writes nothing
g = FakeG([dict(x) for x in insts], [dict(x) for x in steps])
before = json.dumps(g.d, sort_keys=True)
out = B.atera_verify(g, apply=False, browser_file=str(browser), fetch=fetch)
check('dry run writes nothing', json.dumps(g.d, sort_keys=True) == before)
check('one read per Atera place', sorted(calls) == ['/agents', '/contacts', '/customers', '/knowledgebases', '/tickets'], calls)
check('dry run lists what would be marked', len(out['marked']) > 0)
check('password-like keys in the browser file are discarded', out['browser']['discarded_keys'] == ['password'])

# apply
calls.clear()
out = B.atera_verify(g, apply=True, browser_file=str(browser), fetch=fetch)
check('apply: still one read per Atera place', len(calls) == 5, calls)
check('A: nc-1.3 marked done (customer exists)', status(g, 'bf-a', 'nc-1.3') == 'done')
check('A: verify note written', 'Verified in Atera by Grokbot' in (next(r for r in g.d['steps'] if r['OnbInstanceId'] == 'bf-a' and r['StepId'] == 'nc-1.3').get('Notes') or ''))
check('A: contacts ticked', ck(g, 'bf-a').get('contacts') == 'done')
check('A: attachments ticked from browser file', ck(g, 'bf-a').get('attachments') == 'done')
check('A: pw-wifi ticked from browser file', ck(g, 'bf-a').get('pw-wifi') == 'done')
check('A: nc-3.data partial', status(g, 'bf-a', 'nc-3.data') == 'partial')
check('A: nc-4.2 done (2/2 agents) although nc-3.handoff is not done', status(g, 'bf-a', 'nc-4.2') == 'done' and status(g, 'bf-a', 'nc-3.handoff') == 'todo')
check('B: nc-1.3 already done stays done', status(g, 'bf-b', 'nc-1.3') == 'done')
check('B: archived contact not counted -> contacts not ticked', ck(g, 'bf-b').get('contacts') != 'done')
check('B: nc-4.2 stays partial (2 of 5)', status(g, 'bf-b', 'nc-4.2') == 'partial')
check('B: 0 attachments not ticked', ck(g, 'bf-b').get('attachments') != 'done')
check('C (Alpha CIS): no contacts -> not ticked', ck(g, 'ac-c').get('contacts') != 'done')
check('C: signed-out browser read ignored', ck(g, 'ac-c').get('attachments') != 'done')
check('C: 0 agents -> nc-4.2 stays todo', status(g, 'ac-c', 'nc-4.2') == 'todo')
cc = next(c for c in out['clients'] if c['instance'] == 'ac-c')
check('C: IT Information Document ticket reported as a hint only; handoff not marked', cc['atera']['it_document_tickets'] == [5] and status(g, 'ac-c', 'nc-3.handoff') == 'todo')
check('C: brand reported as Alpha CIS', cc['brand'] == 'Alpha CIS')
check('D: needs_input step untouched', status(g, 'bf-d', 'nc-4.2') == 'needs_input')
check('D: N/A contacts stays N/A', ck(g, 'bf-d').get('contacts') == 'skipped')
check('D: person-ticked pw-wifi stays done', ck(g, 'bf-d').get('pw-wifi') == 'done')
check('E: customer missing in Atera -> nc-1.3 not marked', status(g, 'bf-e', 'nc-1.3') == 'todo')
check('nc-4.1 deploy path never ticked automatically', all(ck(g, x, 'nc-4.1') == {} for x in ('bf-a', 'bf-b', 'bf-d')))
check('manual email steps untouched', all(status(g, x, 'nc-1.1') == 'todo' for x in ('bf-a', 'bf-b', 'ac-c', 'bf-d', 'bf-e')))


# KB verification assertions
check('A: KB ticked nc-4.access readout + intake items', all(ck(g, 'bf-a', 'nc-4.access').get(x) == 'done' for x in ('readout-firewall', 'readout-mfa', 'readout-licenses', 'readout-backup', 'intake-business', 'intake-locations', 'intake-it', 'intake-vendors', 'intake-faxvideo', 'intake-remote', 'intake-ticketing')))
check('A: nc-4.access stays partial (never auto-done on manual email step)', status(g, 'bf-a', 'nc-4.access') == 'partial')
check('A: nc-4.network isp-bill-confirm ticked, step stays partial', ck(g, 'bf-a', 'nc-4.network').get('isp-bill-confirm') == 'done' and status(g, 'bf-a', 'nc-4.network') == 'partial')
check('A: nc-4.inventory marked done (all 4 pillars documented)', status(g, 'bf-a', 'nc-4.inventory') == 'done')
check('A: nc-4.12 marked done (rack + patch panel + UPS)', status(g, 'bf-a', 'nc-4.12') == 'done')
check('A: nc-4.docs concerns-gaps/eol/next ticked, step stays partial (human tech review open)', ck(g, 'bf-a', 'nc-4.docs').get('concerns-gaps') == 'done' and ck(g, 'bf-a', 'nc-4.docs').get('concerns-eol') == 'done' and ck(g, 'bf-a', 'nc-4.docs').get('concerns-next') == 'done' and status(g, 'bf-a', 'nc-4.docs') == 'partial')
check('B: placeholders (To confirm/TBD) and empty KB article tick nothing', ck(g, 'bf-b', 'nc-4.access') == {} and status(g, 'bf-b', 'nc-4.access') == 'todo' and status(g, 'bf-b', 'nc-4.inventory') == 'todo' and status(g, 'bf-b', 'nc-4.12') == 'todo')
check('C (Alpha CIS): CLIENTS/Client C section matched for intake-business and intake-remote', ck(g, 'ac-c', 'nc-4.access').get('intake-business') == 'done' and ck(g, 'ac-c', 'nc-4.access').get('intake-remote') == 'done')
check('D: pre-existing skipped/done checklist items never unticked', ck(g, 'bf-d', 'nc-3.data').get('contacts') == 'skipped' and ck(g, 'bf-d', 'nc-3.data').get('pw-wifi') == 'done')

# idempotent
snap = json.dumps([s for s in g.d['steps']], sort_keys=True)
out2 = B.atera_verify(g, apply=True, browser_file=str(browser), fetch=fetch)
check('second apply marks nothing', out2['marked'] == [], out2['marked'])
check('second apply changes no step', json.dumps(g.d['steps'], sort_keys=True) == snap)

# --instance limits scope
g2 = FakeG([dict(x) for x in insts], [dict(x) for x in steps])
B.atera_verify(g2, iid='bf-b', apply=True, fetch=fetch)
check('--instance: only that client changed', status(g2, 'bf-a', 'nc-1.3') == 'todo' and status(g2, 'bf-b', 'nc-1.3') == 'done')

# Atera read failure: nothing guessed
def bad(path):
    if path == '/agents': raise RuntimeError('boom')
    return ATERA[path]
g3 = FakeG([dict(x) for x in insts], [dict(x) for x in steps])
out3 = B.atera_verify(g3, apply=True, fetch=bad)
check('agents read failed -> nc-4.2 untouched', status(g3, 'bf-a', 'nc-4.2') == 'todo' and 'agents' in out3['atera_errors'])
check('agents read failed -> other places still verified', status(g3, 'bf-a', 'nc-1.3') == 'done')

# no browser file: browser-only items reported as needing the browser
g4 = FakeG([dict(x) for x in insts], [dict(x) for x in steps])
out4 = B.atera_verify(g4, apply=False, fetch=fetch)
a = next(c for c in out4['clients'] if c['instance'] == 'bf-a')
check('no browser file: attachments / pw-* reported as needing the browser', any(x['item'] == 'attachments' and x['verified'] is None for x in a['checks']))

real_after = hashlib.md5(REAL_CACHE.read_bytes()).hexdigest() if REAL_CACHE.exists() else None
check('real contacts cache untouched', real_before == real_after)
check('temp contacts cache not written', not pathlib.Path(os.environ['ONB_ATERA_CONTACTS_CACHE']).exists())
print('FAILED: ' + ', '.join(fails) if fails else 'ALL PASS')
sys.exit(1 if fails else 0)
