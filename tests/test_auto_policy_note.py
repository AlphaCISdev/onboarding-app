"""Auto-policy approval notes must never become (or look like) needs_input.
The guide shows the LAST step note as the 'Needs input: ...' reason, so botctl records the auto-policy line in the activity log only,
and the guide skips informational notes when it shows why a step needs input. Fake SharePoint only: no network, no secrets.
Run: python3 tests/test_auto_policy_note.py [REPO_DIR]"""
import importlib.util, io, contextlib, json, os, pathlib, re, subprocess, sys
ROOT = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else pathlib.Path(__file__).resolve().parent.parent
os.environ.setdefault('ONB_ATERA_TICKETS', 'off')
spec = importlib.util.spec_from_file_location('botctl', ROOT / 'bot' / 'botctl.py'); B = importlib.util.module_from_spec(spec); spec.loader.exec_module(B)
fails = []
def check(n, c, x=''): print(('PASS ' if c else 'FAIL ') + n, x if not c else ''); (not c) and fails.append(n)

class FakeG:
    def __init__(self):
        self.inst = [{'_id': 'i1', 'OnbInstanceId': 'c1', 'Title': 'Client One', 'Track': 'new-client', '_created_by_email': 'allen@alphacis.com'}]
        self.steps, self.events = [], []
    def items(self, kind, flt=None):
        rows = {'instances': self.inst, 'steps': self.steps, 'events': self.events}[kind]
        out = []
        for r in rows:
            ok = True
            for k, v in re.findall(r"fields/(\w+) eq '((?:[^']|'')*)'", flt or ''):
                if str(r.get(k) or '') != v.replace("''", "'"): ok = False
            if ok: out.append(dict(r))
        return out
    def update(self, kind, row, f):
        rows = {'instances': self.inst, 'steps': self.steps, 'events': self.events}[kind]
        for r in rows:
            if r['_id'] == row['_id']: r.update(f)
    def create(self, kind, f):
        rows = {'instances': self.inst, 'steps': self.steps, 'events': self.events}[kind]
        rows.append(dict(f, _id=f'{kind}{len(rows)}'))

def fresh(sid='nc-3.1', status='needs_input', notes='[2026-12-08T18:00:00Z Grok Bot] Cynet refused the name'):
    g = FakeG(); g.steps.append({'_id': 's1', 'OnbInstanceId': 'c1', 'StepId': sid, 'Status': status, 'Notes': notes, 'Approved': False, 'BotQueue': 'queued', 'Tag': 'BOT'})
    return g

def run(g, **kw):
    A = type('A', (), dict(instance='c1', step='nc-3.1', status=None, queue=None, result=None, result_file=None))()
    for k, v in kw.items(): setattr(A, k, v)
    B.ticket_sync_all = lambda *a, **k: {'results': []}
    with contextlib.redirect_stdout(io.StringIO()): return B.set_status_cmd(g, A)

B.policy = lambda req, g=None: {'ok': True, 'why': 'domain @alphacis.com'}

# 1. nc-3.1: starting it (queue running) records the auto-policy line in the activity log, not in the notes, and does not change the status
g = fresh(status='todo')
run(g, queue='running')
s = g.steps[0]
check('nc-3.1: auto-policy line NOT written to step notes', 'auto-policy' not in (s.get('Notes') or ''), s.get('Notes'))
check('nc-3.1: auto-policy line written to the activity log', any('auto-policy: no approval needed for nc-3.1' in (e.get('Title') or '') for e in g.events))
check('nc-3.1: queue running leaves status todo', s.get('Status') == 'todo', s.get('Status'))
# 2. a later needs_input keeps its status and notes; no second policy event
run(g, status='needs_input', queue='none', result='Cynet refused the name')
s = g.steps[0]
check('nc-3.1: needs_input stays needs_input (set by the caller), notes untouched by the policy', s['Status'] == 'needs_input' and 'auto-policy' not in s['Notes'])
n_pol = sum('auto-policy: no approval needed' in (e.get('Title') or '') for e in g.events)
run(g, queue='completed')
check('policy event logged once per step', sum('auto-policy: no approval needed' in (e.get('Title') or '') for e in g.events) == n_pol == 1)
# 3. older rows that already carry the note are not logged again
g = fresh(status='todo', notes='[2026-12-08T18:58:48Z Grok Bot] auto-policy: no approval needed for nc-3.1; requester allen@alphacis.com (domain @alphacis.com).')
run(g, queue='running')
check('older row with the note: no duplicate policy event', not any('auto-policy' in (e.get('Title') or '') for e in g.events))
# 4. other gated steps share the same code path
for sid in ('nc-1.3', 'nc-2.1', 'nc-3.3'):
    g = fresh(sid=sid, status='todo')
    A_step = sid
    A = type('A', (), dict(instance='c1', step=sid, status='done', queue='completed', result=None, result_file=None))()
    B.ticket_sync_all = lambda *a, **k: {'results': []}
    try:
        with contextlib.redirect_stdout(io.StringIO()): B.set_status_cmd(g, A)
    except SystemExit as e:
        print('  (skipped', sid, str(e)[:80], ')'); continue
    check(f'{sid}: auto-policy line not in notes', 'auto-policy' not in (g.steps[0].get('Notes') or ''), g.steps[0].get('Notes'))

# 5. guide: the Needs input reason skips the auto-policy note
js = (ROOT / 'app.js').read_text()
def grab(name):
    i = js.index(f'function {name}('); depth = 0
    for j in range(js.index('{', i), len(js)):
        depth += js[j] == '{'; depth -= js[j] == '}'
        if depth == 0: return js[i:j + 1]
consts = '\n'.join(l for l in js.splitlines() if l.startswith(('const NOTE_HEAD', 'const PRESENCE_LINE', 'const INFO_NOTE', 'const RETIRED_TEXT', 'const curCynetHidden')))
_sr = js.index('const shownResult = '); src_shown = js[_sr:js.index('\n', js.index('\n', _sr) + 1)]
src = consts + "\n" + src_shown + "\n" + '\n'.join(grab(n) for n in ('stripPresence', 'parseNotes', 'visibleNoteEntries', 'needsReason'))
notes = "[2026-12-08T18:42:12Z Grok Bot] Auto-queued for Grokbot. Requester: allen@alphacis.com (instance creator).\n[2026-12-08T18:58:48Z Grok Bot] auto-policy: no approval needed for nc-3.1; requester allen@alphacis.com (domain @alphacis.com). Duplicate checks and the other safety rules still apply."
cases = [
  {'notes': notes, 'botResult': "Cynet refused to create the group (HTTP 400): Cynet group names cannot contain '&'."},
  {'notes': notes, 'botResult': ''},
  {'notes': notes + "\n[2026-12-11T16:00:00Z Grok Bot] Waiting on Allen's approval of the Cynet-safe name.", 'botResult': ''},
]
out = json.loads(subprocess.run(['node', '-e', src + '\nconsole.log(JSON.stringify(' + json.dumps(cases) + '.map(needsReason)))'], capture_output=True, text=True, check=True).stdout)
check('guide: needs-input reason = bot result when present', out[0].startswith('Cynet refused'), out)
check('guide: without a result, the auto-policy / auto-queue notes are not shown as the reason', 'auto-policy' not in out[1] and 'Auto-queued' not in out[1], out)
check('guide: a real later note is shown', out[2].startswith("Waiting on Allen"), out)
check('guide: needs row uses needsReason', "v.state === 'needs' ? 'Needs input' + (needsReason(v)" in js)
print('FAILED: ' + ', '.join(fails) if fails else 'ALL PASS'); sys.exit(1 if fails else 0)
