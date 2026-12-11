"""NB-45 (Allen, 2026-12-11): adding an Atera contact through the tool must NEVER make Atera e-mail the client.
No network, no SharePoint, no secrets, and NO real Atera contact: every request is a fake. Run: python3 tests/test_atera_no_email.py [BOT_DIR]"""
import importlib.util, io, contextlib, json, os, pathlib, re, sys, tempfile, types, urllib.request
ROOT = pathlib.Path(__file__).resolve().parent.parent
BOT = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / 'bot'
os.environ['ATERA_WRITE_AUDIT'] = tempfile.mkdtemp() + '/audit.jsonl'
os.environ.pop('ONB_ATERA_NEW_CONTACT_EMAIL_OFF', None)
sys.path.insert(0, str(BOT))
spec = importlib.util.spec_from_file_location('aw', BOT / 'atera_write.py'); W = importlib.util.module_from_spec(spec); spec.loader.exec_module(W)
fails = []
def check(n, c, x=''): print(('PASS ' if c else 'FAIL ') + n, x if not c else ''); (not c) and fails.append(n)
def refused(fn, *a, **k):
    try: fn(*a, **k); return False
    except SystemExit as e: return 'e-mail safety' in str(e) or 'not an allowed' in str(e)

# 1. guard: paths
ok_body = {'Email': 'a@b.example', 'CustomerID': 1, 'Firstname': 'A', 'Lastname': 'B', 'JobTitle': 'CEO', 'IsContactPerson': True}
check('GET anything passes', not refused(W.guard_no_email, 'GET', '/contacts/5/invite'))
for path in ('/contacts/5/invite', '/contacts/5/welcome', '/contacts/5/resetpassword', '/contacts/5/portal', '/contacts/invite', '/customers/1/invite', '/contacts/5/sendemail', '/contacts/'):
    check(f'POST {path} refused', refused(W.guard_no_email, 'POST', path, {}))
for m in ('PUT', 'DELETE', 'PATCH'): check(f'{m} /contacts/5 refused', refused(W.guard_no_email, m, '/contacts/5', {}))
# 1b. guard: body fields
for k in ('SendWelcomeEmail', 'InvitePortal', 'SendInvite', 'Password', 'PortalPassword', 'NotifyContact', 'SendEmail', 'ResetPassword', 'WelcomeTemplateID', 'EmailTemplate', 'Phone', 'MobilePhone', 'InIgnoreMode', 'Unknown'):
    check(f'contact body field {k} refused', refused(W.guard_no_email, 'POST', '/contacts/5', dict(ok_body, **{k: True})))
check('customer body: unknown / invite field refused', refused(W.guard_no_email, 'POST', '/customers', {'CustomerName': 'X', 'SendInvite': True}))
check('plain contact update allowed', not refused(W.guard_no_email, 'POST', '/contacts/5', {'Firstname': 'A', 'IsContactPerson': True}))
check('plain customer create allowed', not refused(W.guard_no_email, 'POST', '/customers', {'CustomerName': 'X', 'Domain': 'x.example'}))
# 1c. tripwire for a real contact create: Atera's 'Send email to new contact' is an account setting the API cannot see
check('contact CREATE refused when the Atera setting is not confirmed OFF', refused(W.guard_no_email, 'POST', '/contacts', ok_body))
check('...but a DRY RUN of it passes the shape check', not refused(W.guard_no_email, 'POST', '/contacts', ok_body, execute=False))
os.environ['ONB_ATERA_NEW_CONTACT_EMAIL_OFF'] = '0'; check('flag 0 still refused', refused(W.guard_no_email, 'POST', '/contacts', ok_body))
os.environ['ONB_ATERA_NEW_CONTACT_EMAIL_OFF'] = '1'; check('flag 1 (person verified) allows a plain contact create', not refused(W.guard_no_email, 'POST', '/contacts', ok_body))
check('flag 1 still refuses an invite field', refused(W.guard_no_email, 'POST', '/contacts', dict(ok_body, SendWelcomeEmail=True)))
del os.environ['ONB_ATERA_NEW_CONTACT_EMAIL_OFF']

# 2. build(): every command builds only allow-listed fields
P = lambda *a: types.SimpleNamespace(**dict(dict(name=None, domain=None, business_number=None, notes=None, customer_id=None, customer_name=None, email=None, firstname=None, lastname=None, job_title=None, contact_person=None, contact_id=None), **dict(zip(('cmd',), a[:1])), **a[1]))
for A in (P('contact-create', dict(customer_id=1, email='a@b.example', firstname='A', lastname='B', job_title='T', contact_person=True)),
          P('contact-update', dict(contact_id=5, firstname='A', contact_person='true')),
          P('customer-create', dict(name='X', domain='x.example', business_number='1', notes='n')),
          P('customer-update', dict(customer_id=1, name='X'))):
    kind, method, path, body = W.build(A)
    allowed = W.CONTACT_FIELDS if kind == 'contact' else W.CUSTOMER_FIELDS
    check(f'build({A.cmd}) uses allow-listed fields only', set(body) <= allowed and not any(W.EMAIL_ACTION_WORDS.search(k) for k in body if k != 'Email'), sorted(body))

# 3. http(): nothing reaches urlopen for a refused request; an allowed one carries no extra keys
sent = []
class R:
    status = 201
    def __enter__(s): return s
    def __exit__(s, *a): return False
    def read(s): return b'{"ActionID": "1"}'
W.atera = lambda: types.SimpleNamespace(token=lambda: ('FAKE', False))
def fake_urlopen(req, timeout=0): sent.append((req.get_method(), req.full_url, json.loads(req.data.decode()) if req.data else None)); return R()
urllib.request.urlopen = fake_urlopen
check('http(): POST /contacts/5/invite never leaves the box', refused(W.http, 'POST', '/contacts/5/invite', {}) and not sent)
check('http(): contact create without the Atera-setting confirmation never leaves the box', refused(W.http, 'POST', '/contacts', ok_body) and not sent)
os.environ['ONB_ATERA_NEW_CONTACT_EMAIL_OFF'] = '1'
W.http('POST', '/contacts', ok_body)
check('http(): the one allowed contact create is a plain POST /contacts with only data fields', len(sent) == 1 and sent[0][0] == 'POST' and sent[0][1].endswith('/api/v3/contacts') and set(sent[0][2]) <= W.CONTACT_FIELDS, sent)
del os.environ['ONB_ATERA_NEW_CONTACT_EMAIL_OFF']

# 4. main(): the CLI. Dry run sends nothing; an --execute contact-create without the confirmation is refused before any request
posts = []
def fake_http(method, path, body=None):
    if method == 'GET': return 200, {'items': [], 'totalPages': 1}
    posts.append((method, path, body)); return 201, {'ActionID': '1'}
W.http = fake_http; W.base_url = lambda: 'https://api.atera.com/api/v3'
def run(*a):
    posts.clear(); out = io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(io.StringIO()):
        try: code = W.main(list(a))
        except SystemExit as e: code = e.code
    return code, out.getvalue()
code, out = run('--no-lookup', 'contact-create', '--customer-id', '1', '--email', 'a@b.example', '--firstname', 'A', '--contact-person')
j = json.loads(out); check('dry run: nothing sent, body has only data fields', code == 0 and not posts and set(j['request']['body']) <= W.CONTACT_FIELDS, out[:200])
code, out = run('--execute', '--approved-by', 'x@alphacis.com', '--tool-request', 'i1', 'contact-create', '--customer-id', '1', '--email', 'a@b.example')
check('--execute contact-create without the Atera confirmation: refused, no request', code == 2 and not posts and 'e-mail safety' in out, out[:200])

# 5. botctl's only contact-create caller passes no e-mail/invite flag
src = (BOT / 'botctl.py').read_text()
m = re.search(r"argv = \['--tool-request', iid, '--approved-by', who, 'contact-create'.*", src)
check('botctl.add_request_contact builds the argv from fixed safe flags only', bool(m) and not re.search(r'invit|welcome|portal|password|notify|send', m.group(0), re.I), m and m.group(0)[:200])
check('botctl never calls contact-update', "'contact-update'" not in src)

# 6. static scan: no code path anywhere posts to an invite/welcome/portal/password endpoint or sets such a field
scan = list(BOT.glob('*.py')) + [pathlib.Path('/workspace/import_atera_existing.py')] if BOT.exists() else []
bad = re.compile(r'''/(invite|welcome|resetpassword|reset-password|sendinvit\w*|portal\w*)\b|['"](SendWelcomeEmail|SendInvite\w*|InvitePortal\w*|SendEmail|NotifyContact|PortalPassword|SendPasswordReset)['"]''', re.I)
hits = []
for f in scan:
    if not f.exists(): continue
    lines = f.read_text().splitlines()
    start = next((i for i, l in enumerate(lines) if l.startswith('def _load')), 0) if f.name == 'atera_write.py' else 0   # skip atera_write's own docstring and guard word-list
    for n, line in enumerate(lines, 1):
        if n <= start: continue
        if bad.search(line) and not line.lstrip().startswith(('#', '"""')) and 'e-mail safety' not in line.lower(): hits.append(f'{f.name}:{n}: {line.strip()[:100]}')
check('static scan: no invite/welcome/portal/password endpoint or field anywhere in the bot code or helpers', not hits, hits[:5])
writers = [f.name for f in BOT.glob('*.py') if re.search(r"method='(POST|PUT|PATCH|DELETE)'|requests\.(post|put|patch|delete)", f.read_text()) and f.name not in ('atera_write.py', 'atera_ticket.py', 'cynet_api.py', 'botctl.py')]
check('static scan: no other module writes over HTTP', not writers, writers)
# atera_ticket may only post tickets/comments, and never carries EndUserEmail (that would create a contact elsewhere)
t = (BOT / 'atera_ticket.py').read_text()
check('atera_ticket: write paths are tickets/comments only', "WRITE_PATHS = (re.compile(r'^/tickets$'), re.compile(r'^/tickets/\\d+$'), re.compile(r'^/tickets/\\d+/comments$'))" in t)
check("atera_ticket: no EndUserEmail / EndUserFirstName in a payload", not re.search(r"""['"]EndUser(Email|FirstName|LastName)['"]""", t))

# 7. the app: the welcome mail is click-only
app = (ROOT / 'app.js').read_text() if (ROOT / 'app.js').exists() else ''
if app:
    lines = [l for l in app.splitlines() if 'openWelcomeDialog(' in l]
    check('app: openWelcomeDialog is defined once and called once, from the click handler', len(lines) == 2 and sum('d.welcome' in l for l in lines) == 1, lines)
    check('app: the mailto is opened only from the dialog submit, behind isTrusted', app.count('openMailto(') == 3 and 'if (!ev.isTrusted) return;' in app)
    check('app: no timer, auto-run or queue references the welcome email', not re.search(r'set(Timeout|Interval)\([^)]*(openWelcome|weForm|weDialog|welcomeMail)', app) and 'requestSubmit' not in app.split('function wireWelcomeDialog')[1][:1800])
    check('app: the welcome code makes no fetch/Graph write besides the event log', 'fetch(' not in app.split('function wireWelcomeDialog')[1].split('function setupHtml')[0])
check('botctl and the bot know nothing of the welcome dialog', not re.search(r'weDialog|openWelcomeDialog|welcome_email', src))
print('FAILED:' if fails else 'ALL PASSED', fails); sys.exit(1 if fails else 0)
