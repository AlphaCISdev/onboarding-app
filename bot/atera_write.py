#!/usr/bin/env python3
"""atera_write - guarded Atera API writes for the onboarding bot: create/update customer and contact. NEVER deletes.

DEFAULT IS A DRY RUN: it prints the exact request (method, URL, body) and the checks it ran, and sends nothing.
APPROVAL POLICY (NB-7, Allen's decision): no approval is needed when the requester is on @alphacis.com or is a guest of the tenant.
A real write needs ALL of:
  --execute                          explicitly leave dry-run
  --instance ID --step STEP_ID       the onboarding step (nc-1.3 for customers, nc-1.3 or ne-2 for contacts). Approval is then ONE of:
                                       * auto-policy (customer writes only): the step's requester (the e-mail of whoever queued it, else the instance
                                         creator; read through botctl) is on @alphacis.com or is a guest. --approved-by is then optional and defaults
                                         to the requester. The audit log records approved_by, approval_source=auto-policy, requester and the reason.
                                       * the 'Approved' tick on the step in the app (any other requester, and ALL contact writes: contacts are
                                         never auto-approved). Needs --approved-by NAME.
  --chat-approval ID                 Allen's chat go-ahead (e.g. t45u). With --execute and --approved-by, this stands in for
                                     the SharePoint tick ONLY for customer-create when no onboarding instance exists yet.
                                     Recorded in the audit log. The duplicate guard still applies.
  --tool-request INSTANCE            an authenticated 'New customer' submission in the onboarding tool (SharePoint instance whose
                                     AteraCustomerId is still 'pending_atera', not archived, with the same name). With --execute and
                                     --approved-by (the submitter's e-mail), this stands in for the SharePoint tick for
                                     customer-create, and for contact-create of the request's OWN main contact only (Allen's decision,
                                     2026-12-03: the contact typed into "+ New client" is added right away; SUPERSEDED 2026-12-11: adding
                                     a contact must NEVER make Atera e-mail the client, see EMAIL SAFETY below). For contact-create the e-mail must equal the request's Contact e-mail and --customer-id must be
                                     the customer just created for that request. Used by botctl process-customer-requests. Audited.
  and the duplicate guard must pass (this is NEVER relaxed by the policy) (customer name/domain, contact e-mail), and the name must match the onboarding's customer
  when an instance is provided.

EMAIL SAFETY (Allen, 2026-12-11): adding a contact through this tool must NEVER cause Atera to e-mail the client.
  * The public v3 CreateContactDTO has NO invite / welcome / portal / password / notify field. So contact bodies are an ALLOW-LIST
    (CONTACT_FIELDS below) and guard_no_email() refuses any other key, any key that looks like an e-mail/invite/portal/password action,
    and any path other than the plain contact/customer write paths. It runs in build(), in main() before anything is sent, and in http().
  * What triggers Atera's own welcome e-mail is an ACCOUNT setting in the Atera UI (Admin > Support and ticketing > Email settings >
    Advanced settings > Automated actions > 'Send email to new contact'), which the API cannot read or change. So a real contact-create
    (--execute) is refused unless the environment says a person verified that setting is OFF: ONB_ATERA_NEW_CONTACT_EMAIL_OFF=1.
  * The only welcome e-mail is the person-clicked, person-confirmed mailto button in the app ('Send welcome email'); the bot never sends it.

Fields: only non-sensitive ones exist. There is deliberately NO flag for address, city, state, ZIP, country, phone, fax, mobile,
coordinates (hard rule: a human fills those in). Rank / contract / SLA / threshold profile are not Atera API fields: set them in the UI.
Secrets: the Atera key is read from the environment/file by /workspace/onboarding/atera_check.py and is never printed or logged.

Usage:
  atera_write.py customer-create --name NAME [--domain D] [--business-number N] [--notes T] [--instance I --step S]
  atera_write.py customer-update --customer-id N [--name NAME] [--domain D] [--business-number N] [--notes T] [--instance I --step S]
  atera_write.py contact-create  (--customer-id N | --customer-name NAME) --email E [--firstname F] [--lastname L] [--job-title T] [--contact-person] [--instance I --step S]
  atera_write.py contact-update  --contact-id N [--firstname F] [--lastname L] [--job-title T] [--contact-person true|false] [--instance I --step S]
  Global flags go BEFORE the sub-command, e.g.  atera_write.py --instance ID --step nc-1.3 --execute --approved-by Allen customer-create --name ...
  Default is a dry run. --no-lookup skips the read-only duplicate lookups (dry run only).
Atera API (official docs): POST /customers, POST /customers/{id} (update), POST /contacts, POST /contacts/{id} (update).
"""
import argparse, datetime, importlib.util, json, os, pathlib, re, sys, urllib.error, urllib.request

HERE = pathlib.Path(__file__).resolve().parent
AUDIT = pathlib.Path(os.environ.get('ATERA_WRITE_AUDIT') or '/workspace/onboarding/state/atera-write-audit.jsonl')
ALLOWED_STEPS = {'customer': ('nc-1.3',), 'contact': ('nc-1.3', 'ne-2')}
WRITE_PATHS = (re.compile(r'^/customers$'), re.compile(r'^/customers/\d+$'), re.compile(r'^/contacts$'), re.compile(r'^/contacts/\d+$'))


# ---- e-mail safety (see EMAIL SAFETY in the module doc) ----
CONTACT_FIELDS = frozenset({'Email', 'CustomerID', 'CustomerName', 'Firstname', 'Lastname', 'JobTitle', 'IsContactPerson'})   # no Phone/Mobile: hard rule; no invite fields exist in the API
CUSTOMER_FIELDS = frozenset({'CustomerName', 'Domain', 'BusinessNumber', 'Notes'})
EMAIL_ACTION_WORDS = re.compile(r'invit|welcome|portal|password|passwd|credential|notif|send_?e?-?mail|sendmail|reset|activat|mailto|template', re.I)
CONTACT_EMAIL_OFF_ENV = 'ONB_ATERA_NEW_CONTACT_EMAIL_OFF'   # '1' = a person verified Atera's 'Send email to new contact' is OFF


def guard_no_email(method, path, body=None, execute=True):
    """Raises SystemExit if this request could trigger an e-mail or invite. GETs always pass. POSTs must go to one of the four plain write paths,
    and the body may contain only allow-listed data fields (the Email field is the contact's address as DATA, never an action).
    execute=False (a dry run) skips only the 'Atera setting verified off' check."""
    if method == 'GET': return
    if method != 'POST' or not any(p.match(path) for p in WRITE_PATHS) or EMAIL_ACTION_WORDS.search(path):
        raise SystemExit(f'refused (e-mail safety): {method} {path} is not a plain contact/customer write')
    allowed = CONTACT_FIELDS if path.startswith('/contacts') else CUSTOMER_FIELDS
    for k, v in (body or {}).items():
        if k not in allowed or (k != 'Email' and EMAIL_ACTION_WORDS.search(k)):
            raise SystemExit(f'refused (e-mail safety): field "{k}" is not allowed in a {path} write (it could trigger an e-mail or invite)')
    if path.startswith('/contacts') and not path.rstrip('/').rsplit('/', 1)[-1].isdigit() and execute and (os.environ.get(CONTACT_EMAIL_OFF_ENV) or '').strip() != '1':
        raise SystemExit(f'refused (e-mail safety): creating a contact can make Atera e-mail the client. Set {CONTACT_EMAIL_OFF_ENV}=1 only after a person confirms Atera > Admin > Support and ticketing > Email settings > Advanced settings > "Send email to new contact" is OFF')


def _load(path, name):
    spec = importlib.util.spec_from_file_location(name, path); m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m); return m


def atera():   # read-only helper that owns the key handling
    return _load('/workspace/onboarding/atera_check.py', 'atera_check')


def base_url():
    legacy = atera().token()[1]
    return 'https://app.atera.com/api/v3' if legacy else 'https://api.atera.com/api/v3'


def http(method, path, body=None):
    """Only GET, or POST to the four whitelisted write paths. There is no DELETE/PUT anywhere in this tool."""
    if method == 'GET': pass
    elif method == 'POST' and any(p.match(path) for p in WRITE_PATHS): pass
    else: raise SystemExit(f'refused: {method} {path} is not an allowed request')
    guard_no_email(method, path, body)
    t, legacy = atera().token()
    h = {'Accept': 'application/json', 'Content-Type': 'application/json'}
    h.update({'X-API-KEY': t} if legacy else {'Authorization': f'Bearer {t}'})
    req = urllib.request.Request(base_url() + path, data=json.dumps(body).encode() if body is not None else None, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            txt = r.read().decode() or 'null'; return r.status, json.loads(txt)
    except urllib.error.HTTPError as e:
        raise SystemExit(f'Atera API error {e.code} on {method} {path}: {e.read().decode()[:300]}')


def get_paged(path):
    out, page = [], 1
    while True:
        sep = '&' if '?' in path else '?'
        _, d = http('GET', f'{path}{sep}page={page}&itemsInPage=50')
        out += d.get('items', [])
        if page >= d.get('totalPages', 1): return out
        page += 1


def norm(s):
    """Compact normalised name (namematch.compact): case, punctuation and filler words (Inc, LLC, Co, The ...) ignored, so
    'MEM' == 'M.E.M. LLC'. Used for every 'is this the same customer' equality below."""
    sys.path.insert(0, str(HERE)); import namematch
    return namematch.compact(s)


def dup_customers(name, domain, customers):
    n, d = norm(name), (domain or '').casefold().strip()
    hits = []
    for c in customers:
        why = []
        if n and norm(c.get('CustomerName')) == n: why.append('same name')
        if d and (c.get('Domain') or '').casefold().strip() == d: why.append('same domain')
        if why: hits.append({'CustomerID': c.get('CustomerID'), 'CustomerName': c.get('CustomerName'), 'Domain': c.get('Domain'), 'match': why})
    return hits


def approval_check(kind, instance, step_id, customer_name=None, customer_id=None):
    """Read-only: the auto-approval policy for the step's requester, or the step's Approved tick in SharePoint (via botctl), and that this write belongs to that onboarding."""
    res = {'checked': False, 'ok': False, 'problems': []}
    if not (instance and step_id):
        res['problems'].append('no --instance/--step given: approval cannot be verified'); return res
    if step_id not in ALLOWED_STEPS[kind]:
        res['problems'].append(f'step {step_id} cannot authorize a {kind} write (allowed: {", ".join(ALLOWED_STEPS[kind])})'); return res
    try:
        sys.path.insert(0, str(HERE)); import botctl
        g = botctl.Graph(); i = botctl.instance(g, instance); s = botctl.step(g, instance, step_id)
    except SystemExit as e:
        res['problems'].append(f'could not read the onboarding from SharePoint: {e}'); return res
    res['checked'] = True
    res.update(instance_name=i.get('Title'), step=step_id, approved=bool(s.get('Approved')), approved_by_in_app=s.get('ApprovedBy') or '', status=s.get('Status'))
    req = botctl.requester(i, s); pol = botctl.policy(req, g)
    tick = bool(s.get('Approved')); auto = pol['ok'] and kind == 'customer'
    res.update(requester=req, policy=pol, source='tick' if tick else ('auto-policy' if auto else None))
    if not tick and not auto:
        res['problems'].append('approval is NOT ticked on this step in the app' + (f' and the requester is not covered by the auto-approval policy ({pol["why"]})' if kind == 'customer' else ' (contacts are never auto-approved)'))
    if s.get('Status') == 'done': res['problems'].append('step is already done')
    if kind == 'customer' and customer_name is not None:
        a, b = norm(i.get('Title')), norm(customer_name)
        if not (a and b and (a == b or a in b or b in a)): res['problems'].append(f'customer name does not match the onboarding "{i.get("Title")}"')
    if customer_id is not None and i.get('AteraCustomerId') and str(customer_id) != str(i.get('AteraCustomerId')):
        res['problems'].append(f'customer id {customer_id} is not the onboarding\'s Atera customer ({i.get("AteraCustomerId")})')
    res['ok'] = not res['problems']; return res


def build(A):
    """-> (kind, method, path, body, dup_check_fn)"""
    def put(d, k, v):
        if v not in (None, ''): d[k] = v
    b = {}
    if A.cmd == 'customer-create':
        b['CustomerName'] = A.name.strip(); put(b, 'Domain', A.domain); put(b, 'BusinessNumber', A.business_number); put(b, 'Notes', A.notes)
        return 'customer', 'POST', '/customers', b
    if A.cmd == 'customer-update':
        put(b, 'CustomerName', A.name); put(b, 'Domain', A.domain); put(b, 'BusinessNumber', A.business_number); put(b, 'Notes', A.notes)
        if not b: raise SystemExit('nothing to update')
        return 'customer', 'POST', f'/customers/{int(A.customer_id)}', b
    if A.cmd == 'contact-create':
        if not re.match(r'^[^@\s]+@[^@\s]+\.[^@\s]+$', A.email or ''): raise SystemExit('a valid --email is required')
        if not (A.customer_id or A.customer_name): raise SystemExit('--customer-id or --customer-name is required')
        b['Email'] = A.email.strip()
        if A.customer_id: b['CustomerID'] = int(A.customer_id)
        else: b['CustomerName'] = A.customer_name.strip()
        put(b, 'Firstname', A.firstname); put(b, 'Lastname', A.lastname); put(b, 'JobTitle', A.job_title)
        if A.contact_person: b['IsContactPerson'] = True
        return 'contact', 'POST', '/contacts', b
    if A.cmd == 'contact-update':
        put(b, 'Firstname', A.firstname); put(b, 'Lastname', A.lastname); put(b, 'JobTitle', A.job_title)
        if A.contact_person is not None: b['IsContactPerson'] = A.contact_person == 'true'
        if not b: raise SystemExit('nothing to update')
        return 'contact', 'POST', f'/contacts/{int(A.contact_id)}', b
    raise SystemExit('unknown command')


def audit(rec):
    try:
        AUDIT.parent.mkdir(parents=True, exist_ok=True)
        with AUDIT.open('a') as f: f.write(json.dumps(dict(rec, ts=datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds')), default=str) + '\n')
    except OSError as e: print(f'warning: audit log not written: {e}', file=sys.stderr)


def tool_request_check(instance, customer_name, approved_by):
    """Read-only: the instance is a pending 'New customer' request from the tool and matches the customer being created."""
    res = {'checked': False, 'ok': False, 'source': 'tool-request', 'instance': instance, 'approved_by': (approved_by or '').strip(), 'problems': []}
    if not re.match(r'^[^@\s]+@[^@\s]+\.[^@\s]+$', res['approved_by']):
        res['problems'].append('--approved-by must be the submitter\'s e-mail address for a tool request'); return res
    try:
        sys.path.insert(0, str(HERE)); import botctl
        g = botctl.Graph(); i = botctl.instance(g, instance)
    except SystemExit as e:
        res['problems'].append(f'could not read the request from SharePoint: {e}'); return res
    res['checked'] = True; res['instance_name'] = i.get('Title')
    if (i.get('AteraCustomerId') or '').strip() != 'pending_atera': res['problems'].append('the instance is not a pending Atera request (AteraCustomerId is not pending_atera)')
    if i.get('Archived'): res['problems'].append('the request is archived')
    if norm(i.get('Title')) != norm(customer_name): res['problems'].append(f'customer name does not match the request "{i.get("Title")}"')
    res['ok'] = not res['problems']; return res


def tool_contact_check(instance, customer_id, email, approved_by):
    """Read-only: contact-create for a 'New customer' request is allowed only for the contact typed into that request,
    on the Atera customer created for it (the instance is still pending_atera, or already holds this customer id)."""
    res = {'checked': False, 'ok': False, 'source': 'tool-request', 'instance': instance, 'approved_by': (approved_by or '').strip(), 'problems': []}
    if not re.match(r'^[^@\s]+@[^@\s]+\.[^@\s]+$', res['approved_by']):
        res['problems'].append('--approved-by must be the submitter\'s e-mail address for a tool request'); return res
    if not customer_id: res['problems'].append('--customer-id is required for a tool-request contact'); return res
    try:
        sys.path.insert(0, str(HERE)); import botctl
        g = botctl.Graph(); i = botctl.instance(g, instance)
    except SystemExit as e:
        res['problems'].append(f'could not read the request from SharePoint: {e}'); return res
    res['checked'] = True; res['instance_name'] = i.get('Title')
    at = (i.get('AteraCustomerId') or '').strip()
    if at not in ('pending_atera', str(customer_id)): res['problems'].append(f'the request is linked to Atera customer "{at}", not {customer_id}')
    if i.get('Archived'): res['problems'].append('the request is archived')
    m = re.search(r'<([^>]+)>', botctl.parse_request(i.get('Notes')).get('Contact') or '')
    want = (m.group(1) if m else '').strip().casefold()
    if not want: res['problems'].append('the request has no contact e-mail')
    elif want != (email or '').strip().casefold(): res['problems'].append('the e-mail is not the contact typed into this request')
    # the customer must be the one created for this request (same name)
    try:
        _, cur = http('GET', f'/customers/{int(customer_id)}')
        import namematch
        chosen = namematch.parse_choice(i.get('Notes'), 'Customer')   # the user chose this existing client in the form: its name may differ from the typed one
        if not (chosen and chosen[0] == 'existing' and str(chosen[1]) == str(customer_id)) and norm(cur.get('CustomerName')) != norm(i.get('Title')):
            res['problems'].append(f'Atera customer {customer_id} is "{cur.get("CustomerName")}", not "{i.get("Title")}"')
    except Exception as e: res['problems'].append(f'could not read Atera customer {customer_id}: {str(e)[:100]}')
    res['ok'] = not res['problems']; return res


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--execute', action='store_true', help='really send the request (default: dry run)')
    ap.add_argument('--approved-by', help='who approved this exact change in chat (required with --execute)')
    ap.add_argument('--chat-approval', help='chat go-ahead id (e.g. t45u); with --approved-by, may stand in for the SharePoint tick on a pre-instance customer-create')
    ap.add_argument('--tool-request', metavar='INSTANCE', help='authenticated New customer submission in the tool (pending_atera instance); stands in for the SharePoint tick on customer-create only')
    ap.add_argument('--instance'); ap.add_argument('--step')
    ap.add_argument('--no-lookup', action='store_true', help='dry run only: skip the read-only duplicate lookups')
    sp = ap.add_subparsers(dest='cmd', required=True)
    a = sp.add_parser('customer-create'); a.add_argument('--name', required=True); a.add_argument('--domain'); a.add_argument('--business-number'); a.add_argument('--notes')
    a = sp.add_parser('customer-update'); a.add_argument('--customer-id', required=True, type=int); a.add_argument('--name'); a.add_argument('--domain'); a.add_argument('--business-number'); a.add_argument('--notes')
    a = sp.add_parser('contact-create'); a.add_argument('--customer-id', type=int); a.add_argument('--customer-name'); a.add_argument('--email', required=True)
    a.add_argument('--firstname'); a.add_argument('--lastname'); a.add_argument('--job-title'); a.add_argument('--contact-person', action='store_true')
    a = sp.add_parser('contact-update'); a.add_argument('--contact-id', required=True, type=int); a.add_argument('--firstname'); a.add_argument('--lastname'); a.add_argument('--job-title')
    a.add_argument('--contact-person', choices=['true', 'false'])
    A = ap.parse_args(argv)
    kind, method, path, body = build(A)
    try: guard_no_email(method, path, body, execute=A.execute)   # a dry run only needs the shape check
    except SystemExit as e: print(json.dumps({'mode': 'REFUSED', 'problems': [str(e)], 'result': 'REFUSED: nothing sent'}, indent=1)); return 2
    out = {'mode': 'EXECUTE' if A.execute else 'DRY RUN (nothing sent)', 'request': {'method': method, 'url': base_url() + path, 'body': body}, 'checks': {}}
    problems = []
    if A.execute and A.no_lookup: problems.append('--no-lookup is dry-run only')
    chat = (getattr(A, 'chat_approval', None) or '').strip()
    if chat:
        if A.cmd != 'customer-create' or A.instance or A.step:
            problems.append('--chat-approval is only for customer-create before an onboarding exists (omit --instance and --step)')
        if A.execute and not (A.approved_by or '').strip():
            problems.append('--chat-approval also needs --approved-by')
    tool = (getattr(A, 'tool_request', None) or '').strip()
    if tool:
        if A.cmd not in ('customer-create', 'contact-create') or A.instance or A.step or chat:
            problems.append('--tool-request is only for customer-create, or contact-create of the request\'s own contact (omit --instance, --step and --chat-approval)')
        if A.execute and not (A.approved_by or '').strip():
            problems.append('--tool-request also needs --approved-by (the submitter\'s e-mail)')
    # duplicate guard (read-only GETs)
    if not A.no_lookup:
        if A.cmd == 'customer-create':
            hits = dup_customers(body['CustomerName'], body.get('Domain'), get_paged('/customers'))
            out['checks']['duplicate_customer'] = {'matches': hits, 'ok': not hits}
            if hits: problems.append('duplicate guard: a customer with the same name/domain already exists (use customer-update on it instead)')
        elif A.cmd == 'customer-update':
            _, cur = http('GET', f'/customers/{A.customer_id}')
            out['checks']['current'] = {k: cur.get(k) for k in ('CustomerID', 'CustomerName', 'Domain', 'BusinessNumber')}
            out['checks']['diff'] = {k: {'from': cur.get(k), 'to': v} for k, v in body.items() if cur.get(k) != v}
            if 'CustomerName' in body or 'Domain' in body:
                others = [h for h in dup_customers(body.get('CustomerName', ''), body.get('Domain'), get_paged('/customers')) if h['CustomerID'] != A.customer_id]
                out['checks']['duplicate_customer'] = {'matches': others, 'ok': not others}
                if others: problems.append('duplicate guard: another customer already has that name/domain')
        elif A.cmd == 'contact-create':
            cid = A.customer_id
            if not cid:
                m = [c for c in get_paged('/customers') if norm(c.get('CustomerName')) == norm(A.customer_name)]
                if len(m) != 1: problems.append(f'customer name "{A.customer_name}" matched {len(m)} customers; use --customer-id')
                else: cid = m[0]['CustomerID']
            em = body['Email'].casefold()
            same = [{'EndUserID': c.get('EndUserID'), 'CustomerID': c.get('CustomerID'), 'Email': c.get('Email')} for c in get_paged('/contacts') if (c.get('Email') or '').casefold() == em]
            here = [c for c in same if cid and c['CustomerID'] == cid]
            out['checks']['duplicate_contact'] = {'same_customer': here, 'other_customers': [c for c in same if c not in here], 'ok': not here}
            if here: problems.append('duplicate guard: that e-mail already exists as a contact on this customer')
    # approval: SharePoint tick, or a recorded chat go-ahead for a pre-instance customer-create
    if tool and A.cmd == 'customer-create' and not A.instance and not A.step and not chat:
        appr = tool_request_check(tool, body.get('CustomerName'), A.approved_by)
    elif tool and A.cmd == 'contact-create' and not A.instance and not A.step and not chat:
        appr = tool_contact_check(tool, A.customer_id, body.get('Email'), A.approved_by)
    elif chat and A.cmd == 'customer-create' and not A.instance and not A.step and (A.approved_by or '').strip():
        appr = {'checked': True, 'ok': True, 'source': 'chat', 'chat_approval': chat, 'approved_by': A.approved_by.strip()}
    else:
        appr = approval_check(kind, A.instance, A.step, customer_name=body.get('CustomerName') if A.cmd == 'customer-create' else None,
                              customer_id=A.customer_id if A.cmd == 'customer-update' else (A.customer_id if A.cmd == 'contact-create' else None))
    out['checks']['approval'] = appr
    if A.execute and not appr['ok']: problems += ['approval check failed: ' + p for p in appr['problems']]
    approver = (A.approved_by or '').strip() or (appr.get('requester') if appr.get('source') == 'auto-policy' else '')
    if A.execute and not approver: problems.append('--approved-by NAME is required with --execute (it defaults to the requester only under the auto-approval policy)')
    out['problems'] = problems
    audit_base = {'cmd': A.cmd, 'instance': A.instance, 'step': A.step, 'approved_by': approver or A.approved_by, 'chat_approval': chat or None, 'tool_request': tool or None,
                  'approval_source': appr.get('source') or ('chat' if chat else 'tool-request' if tool else None), 'auto_policy': appr.get('source') == 'auto-policy',
                  'requester': appr.get('requester'), 'policy': (appr.get('policy') or {}).get('why')}
    if A.execute and problems:
        out['result'] = 'REFUSED: nothing sent'; audit(dict(audit_base, result='refused', problems=problems))
        print(json.dumps(out, indent=1, default=str)); return 2
    if not A.execute:
        out['result'] = 'dry run only: nothing was sent' + ('' if not problems else ' (an --execute would currently be refused)')
        if not appr['ok']: out['execute_would_be_refused_because'] = problems + appr.get('problems', [])
        audit(dict(audit_base, dry_run=True, problems=problems + appr.get('problems', [])))
        print(json.dumps(out, indent=1, default=str)); return 0
    status, resp = http(method, path, body)
    out['result'] = {'http_status': status, 'response': resp}
    audit(dict(audit_base, method=method, path=path, body_keys=sorted(body), http_status=status, result='executed'))
    if A.cmd == 'customer-create':   # the API returns only an ActionID: look the new id up (read-only)
        new = [c for c in get_paged('/customers') if norm(c.get('CustomerName')) == norm(body['CustomerName'])]
        out['new_customer'] = [{'CustomerID': c['CustomerID'], 'CustomerName': c['CustomerName']} for c in new]
    out['next'] = f'record the result with: botctl.py set-status {A.instance} {A.step} --status ... (this tool does not write to SharePoint)'
    print(json.dumps(out, indent=1, default=str)); return 0


if __name__ == '__main__':
    sys.exit(main())
