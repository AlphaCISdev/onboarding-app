"""Cynet group-name override (Allen approved Cynet-safe names, Dec 11 2026): a client whose Atera name has & , or ' may use the approved
Cynet-safe name, stored as an instance note line 'Cynet group name: <name> (approved by ...)'. Offline: no network, no Cynet, no SharePoint.
Run: python3 tests/test_cynet_group_override.py [REPO_DIR]"""
import importlib.util, pathlib, sys
ROOT = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else pathlib.Path(__file__).resolve().parent.parent
def load(n):
    spec = importlib.util.spec_from_file_location(n, ROOT / 'bot' / f'{n}.py'); m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m); return m
B = load('botctl'); C = load('cynet_api')
fails = []
def check(n, c, x=''): print(('PASS ' if c else 'FAIL ') + n, x if not c else ''); (not c) and fails.append(n)

APPROVED = [
  ('Blooming Blinds of Cumming & Johns Creek', 'Blooming Blinds of Cumming and Johns Creek'),
  ('CB Smith & Associates, P.C.', 'CB Smith and Associates P.C.'),
  ('Lott Metal and Commercial Roofing, LLC', 'Lott Metal and Commercial Roofing LLC'),
  ("Travelin' Tom's Coffee of South Baton Rouge", 'Travelin Toms Coffee of South Baton Rouge'),
]
def inst(notes=''): return {'OnbInstanceId': 'x', 'Title': 't', 'Notes': notes}
def line(n, by='Allen'): return f'[2026-12-11T16:20:00Z Grok Bot] Cynet group name: {n} (approved by {by})'

for atera, safe in APPROVED:
    check(f'{safe!r} is a Cynet-safe form of {atera!r}', B.cynet_safe_equivalent(safe, atera))
    check(f'override used for {atera!r}', B.cynet_group_name(inst(line(safe)), atera) == safe)
    check(f'no override -> exact Atera name for {atera!r}', B.cynet_group_name(inst('[x] Auto-run Grokbot steps: on'), atera) == atera)
# rejected overrides
check("override with a rejected character refused", not B.cynet_safe_equivalent('CB Smith & Associates PC', 'CB Smith & Associates, P.C.'))
check("override naming another client refused", not B.cynet_safe_equivalent('Fernway', 'CB Smith & Associates, P.C.'))
check("invalid stored override ignored (exact Atera name kept)", B.cynet_group_name(inst(line('Fernway')), 'CB Smith & Associates, P.C.') == 'CB Smith & Associates, P.C.')
check('empty override refused', not B.cynet_safe_equivalent('', 'Fernway'))
check('approved-by text with parentheses is stripped', B.cynet_group_override(inst(line('Lott Metal and Commercial Roofing LLC', 'Allen (Dec 11, 11:15 AM ET)'))) == 'Lott Metal and Commercial Roofing LLC')
# latest line wins; toggle lines untouched
notes = line('Lott Metal and Commercial Roofing LLC') + '\n[2026-12-11T16:21:00Z Grok Bot] Grokbot pushes Cynet: off'
check('override read alongside the push toggle', B.cynet_group_name(inst(notes), 'Lott Metal and Commercial Roofing, LLC') == 'Lott Metal and Commercial Roofing LLC')
check('push toggle still read', B.cynet_push_flag(inst(notes)) is False)
notes2 = notes + '\n' + line('Lott Metal and Commercial Roofing, LLC'.replace(',', ''))
check('latest override line wins', B.cynet_group_override(inst(notes2)) == 'Lott Metal and Commercial Roofing LLC')
# a normal name: override equal to the Atera name is fine, a different one is not
check('same name is equivalent', B.cynet_safe_equivalent('Fernway', 'Fernway'))
check('different normal name refused', not B.cynet_safe_equivalent('Fernwayy', 'Fernway'))

# create-group: the approved override is accepted, the raw Atera name and other names are refused
groups = [{'DbId': 72, 'Name': 'Blooming Blinds of Cumming and Johns Creek', 'PlatformType': 1}]
C.list_groups = lambda A=None: groups
C.atera_customer = lambda cid: 'Blooming Blinds of Cumming & Johns Creek'
C.onboarding = lambda iid, st: dict(customer_id='247', atera_state='ready', instance_name='Blooming Blinds of Cumming & Johns Creek', approved=False, status='needs_input', requester='allen@alphacis.com', policy={'ok': True, 'why': 'domain @alphacis.com'})
C.approved_group_name = lambda iid, an: 'Blooming Blinds of Cumming and Johns Creek'
A = lambda name: type('A', (), dict(name=name, instance='blooming', step='nc-3.1', parent_guid=None, clients_guid=None, execute=False))()
_, bad = C.checks(A('Blooming Blinds of Cumming and Johns Creek'))
check('create-group accepts the approved override (duplicate check then refuses: already exists)', any('already exists' in b for b in bad) and not any('not EXACTLY' in b or 'not the approved' in b for b in bad), bad)
_, bad = C.checks(A('Blooming Blinds of Cumming & Johns Creek'))
check('create-group refuses the raw Atera name when an override is approved', any('not the approved Cynet group name' in b for b in bad), bad)
_, bad = C.checks(A('Something Else'))
check('create-group refuses any other name', any('not the approved Cynet group name' in b for b in bad), bad)
C.approved_group_name = lambda iid, an: an
groups.clear()
_, bad = C.checks(A('Blooming Blinds of Cumming & Johns Creek'))
check('without an override the exact Atera name is still required and accepted', not bad, bad)
_, bad = C.checks(A('Blooming Blinds of Cumming and Johns Creek'))
check('without an override a different name is refused', any('not EXACTLY' in b for b in bad), bad)
print('FAILED: ' + ', '.join(fails) if fails else 'ALL PASS'); sys.exit(1 if fails else 0)
