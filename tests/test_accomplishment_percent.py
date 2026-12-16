"""Per-accomplishment completion percentage (Allen approved, Dec 16 2026, 5:19 PM ET). Offline: no network, no SharePoint.
Checks botctl.progress(steps, instance) and the guide's progress()/accomplishments() in app.js (run in node) give the same numbers.
Run: python3 tests/test_accomplishment_percent.py [REPO_DIR]"""
import importlib.util, json, pathlib, subprocess, sys
ROOT = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else pathlib.Path(__file__).resolve().parent.parent
spec = importlib.util.spec_from_file_location('botctl', ROOT / 'bot' / 'botctl.py'); B = importlib.util.module_from_spec(spec); spec.loader.exec_module(B)
fails = []
def check(n, c, x=''): print(('PASS ' if c else 'FAIL ') + n, x if not c else ''); (not c) and fails.append(n)

BF = '[2026-12-08T12:00:00Z Grok Bot] Company / brand: Best Fit IT'
AC = '[2026-12-08T12:00:00Z Grok Bot] Company / brand: Alpha CIS'
def row(sid, st='todo', detail=None, sort=0):
    return {'OnbInstanceId': 'x', 'StepId': sid, 'Status': st, 'Detail': json.dumps(detail) if detail is not None else '', 'Sort': sort, 'IsCustom': False}
cat = {s['id']: s for s in B.catalog()['tracks']['new-client']['steps']}
ALL = list(cat)

def base(overrides):
    rows = [row(s) for s in ALL]
    for r in rows:
        if r['StepId'] in overrides:
            st, d = overrides[r['StepId']]
            r['Status'] = st; r['Detail'] = json.dumps(d) if d is not None else ''
    return rows

def run(notes, overrides):
    inst = {'OnbInstanceId': 'x', 'Title': 't', 'Track': 'new-client', 'Notes': notes}
    rows = base(overrides)
    rows = B.drop_cynet_rows(None, rows, {'x': inst})
    return B.progress(rows, inst), inst, rows

# Best Fit IT: 23 visible steps; checklist steps nc-4.access 14, nc-4.1 3, nc-4.network 1, nc-4.docs 4, nc-3.data 7 = 29 lines; nc-2.5 (1 line) is N/A
billing_na = {'nc-2.1': ('skipped', None), 'nc-2.invoice': ('skipped', None), 'nc-2.5': ('skipped', None)}
p, _, _ = run(BF, dict(billing_na, **{'nc-1.3': ('done', None), 'nc-4.2': ('done', None),
    'nc-3.data': ('partial', {'checklist': {'contacts': 'done', 'attachments': 'done'}})}))
check('Best Fit IT: 44 applicable accomplishments (15 plain steps + 29 lines)', p['applicable'] == 44, p)
check('Best Fit IT: N/A = 3 (nc-2.1, nc-2.invoice, nc-2.5 with its line)', p['na'] == 3, p)
check('Best Fit IT: 2 done steps + 2 ticked lines = 4 done, 9%', p['done'] == 4 and p['percent'] == 9, p)
check('step counts kept for client status', p['steps']['done'] == 2 and p['steps']['partial'] == 1, p)

# partial step counts by its lines, not half a step
p1, _, _ = run(BF, dict(billing_na, **{'nc-3.data': ('partial', {'checklist': {'contacts': 'done'}})}))
check('partial nc-3.data with 1 of 7 ticked = 1 accomplishment', p1['done'] == 1, p1)
# partial step without checklist (agent check) = 0 of 1
p2, _, _ = run(BF, dict(billing_na, **{'nc-4.2': ('partial', None)}))
check('partial agent check (no checklist) counts 0', p2['done'] == 0 and p2['applicable'] == 44, p2)
# N/A checklist line left out
p3, _, _ = run(BF, dict(billing_na, **{'nc-3.data': ('partial', {'checklist': {'contacts': 'done', 'pw-wifi': 'skipped'}})}))
check('N/A checklist line left out of the total', p3['applicable'] == 43 and p3['done'] == 1 and p3['na'] == 4, p3)
# done step with checklist whose lines were never stored counts all lines done
p4, _, _ = run(BF, dict(billing_na, **{'nc-4.access': ('done', None)}))
check('done step with a 14-line checklist counts 14 done', p4['done'] == 14, p4)
# done step with a stored N/A line: that line stays out
p5, _, _ = run(BF, dict(billing_na, **{'nc-4.access': ('done', {'checklist': {'intake-hipaa': 'skipped'}})}))
check('done step: stored N/A line stays out, other 13 done', p5['done'] == 13 and p5['applicable'] == 43, p5)
# N/A step with checklist: its lines are out
p6, _, _ = run(BF, dict(billing_na, **{'nc-4.access': ('skipped', None)}))
check('N/A step with checklist: its 14 lines are out', p6['applicable'] == 30 and p6['na'] == 17, p6)

# Alpha CIS: Cynet steps count (nc-3.1, nc-3.2, nc-3.3, nc-3.agents = 4 more plain steps when nc-3.3 has no per-machine boxes)
pa, _, _ = run(AC, {'nc-3.1': ('done', None)})
pb, _, _ = run(BF, {'nc-3.1': ('done', None)})
check('Alpha CIS counts the 4 Cynet steps', pa['applicable'] == pb['applicable'] + 4, (pa, pb))
check('Alpha CIS: done Cynet group counts', pa['done'] == 1 and pb['done'] == 0, (pa, pb))
check('no brand line = Alpha CIS', run('', {'nc-3.1': ('done', None)})[0]['applicable'] == pa['applicable'])
# Alpha CIS manual Cynet install: one line per Atera machine
mach = {'checklist_items': [{'id': 'm-a', 'label': 'A'}, {'id': 'm-b', 'label': 'B'}, {'id': 'm-c', 'label': 'C'}], 'checklist': {'m-a': 'done'}}
pc, _, _ = run(AC, {'nc-3.3': ('todo', mach)})
check('Alpha CIS manual nc-3.3: 3 machine lines replace the 1 step, 1 ticked', pc['applicable'] == pa['applicable'] + 2 and pc['done'] == 1, (pc, pa))

# JS guide gives the same numbers
JS = r'''
const fs=require('fs'), vm=require('vm');
const src=fs.readFileSync(process.argv[2],'utf8');
const grab=(n)=>{const i=src.indexOf(n); let d=0; for(let k=src.indexOf('{',i);k<src.length;k++){ if(src[k]==='{')d++; else if(src[k]==='}'){d--; if(!d) return src.slice(i,k+1);} }};
const line=(re)=>src.match(re)[0];
const ctx={}; vm.createContext(ctx);
vm.runInContext([line(/^const STATUSES = .*$/m), line(/^const QSTATES = .*$/m), grab('function detailObj('), grab('function checklistItems('), grab('function checklistState('), grab('function progress('), grab('function accomplishments(')].join('\n')+';globalThis.P=progress;', ctx);
const cases=JSON.parse(fs.readFileSync(0,'utf8'));
console.log(JSON.stringify(cases.map(c=>{const P=ctx.P(c); return {percent:P.percent, applicable:P.acc.applicable, done:P.acc.done, na:P.acc.na};})));
'''
cases_in, expect = [], []
for notes, ov in [(BF, dict(billing_na, **{'nc-1.3': ('done', None), 'nc-4.2': ('done', None), 'nc-3.data': ('partial', {'checklist': {'contacts': 'done', 'attachments': 'done'}})})),
                  (BF, dict(billing_na, **{'nc-4.access': ('done', {'checklist': {'intake-hipaa': 'skipped'}})})),
                  (BF, dict(billing_na, **{'nc-4.access': ('skipped', None), 'nc-3.data': ('partial', {'checklist': {'pw-wifi': 'skipped'}})})),
                  (AC, {'nc-3.1': ('done', None), 'nc-3.3': ('todo', mach)}),
                  (AC, {'nc-3.agents': ('partial', None)})]:
    p, inst, rows = run(notes, ov)
    views = []
    for r in rows:
        d = cat.get(r['StepId'], {})
        v = dict(d); v.update({'id': r['StepId'], 'status': r['Status'], 'detail': r['Detail'], 'def': d})
        if r['StepId'] == 'nc-3.3': v['manualInstall'] = B.cynet_manual(inst)
        views.append(v)
    cases_in.append(views); expect.append({k: p[k] for k in ('percent', 'applicable', 'done', 'na')})
try:
    import tempfile
    with tempfile.NamedTemporaryFile('w', suffix='.js', delete=False) as f: f.write(JS)
    js = json.loads(subprocess.run(['node', f.name, str(ROOT / 'app.js')], input=json.dumps(cases_in), capture_output=True, text=True, check=True).stdout)
    for n, (a, e) in enumerate(zip(js, expect)):
        check(f'guide (app.js) matches botctl, case {n + 1}', a == e, (a, e))
except Exception as ex:
    check('guide (app.js) check ran in node', False, repr(ex))

print('FAILED: ' + ', '.join(fails) if fails else 'ALL PASS')
sys.exit(1 if fails else 0)
