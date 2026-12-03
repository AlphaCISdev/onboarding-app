#!/usr/bin/env python3
"""cynet_api - guarded Cynet SaaS API helper for onboarding step nc-3.1 (create the Cynet site, using the exact Atera customer name). NEVER deletes.

Cynet public API (SaaS V3, https://help.api.cynet.com, API "Cynet 360 Settings"), base https://<tenant>.api.cynet.com/api/v2:
  POST /login                              {"accessKey","secretKey"} -> {"access": <JWT, ~20 min>}      (Authorization: Bearer <JWT>)
  GET  /sites/{parentSiteGuid}/all         direct child sites of a site (search, page, pageSize, orderBy)
  POST /sites/{parentSiteGuid}             Add Site, body CreateSiteInput {name, type, billingType, comment, contacts[<=1]}
  GET  /sites/{siteGuid}/{os}/agent-script install script; contains the site install token ("-tkn <guid>")
The parentSiteGuid CANNOT be read through the API (Cynet doc: "Contact Cynet Support"); it is also in the Cynet console URL of the parent site
(for Alpha CIS this is the "AlphaCIS Clients" site). Put it in /home/box/.config/cynet/parent_site_guid (one line), or env CYNET_PARENT_SITE_GUID,
or --parent-guid. Without it list-sites / find-site / create-site cannot run and the step stays browser-based (needs_input).

Credentials: /home/box/.config/cynet/access_key, secret_key, api_base (override dir with env CYNET_CONFIG_DIR). They and every token are NEVER printed,
logged, or put in an error message. A User-Agent header is required (Cloudflare returns 403 without one). Transient 5xx/429/network errors are retried.

Usage (global flags BEFORE the sub-command):
  cynet_api.py auth-check                                   login only; prints ok + minutes of validity
  cynet_api.py list-sites                                   read-only: guid/name/type/status of the parent's child sites
  cynet_api.py find-site --name NAME                        read-only: exact (case-insensitive) match
  cynet_api.py [--execute] create-site --name NAME --instance ID --step nc-3.1 [--contact-name N --contact-email E] [--billing-type Client|TryAndBuy]
        DRY RUN by default (prints the exact request and every check, sends nothing). --execute needs ALL of:
        * name EXACTLY equals the Atera customer name (read with atera_check.py customer <id>, id = the onboarding's AteraCustomerId)
        * approval for the step: the 'Approved' tick in the app, or the auto-policy (requester on @alphacis.com / guest), read through botctl
        * no existing site with that name (exact, case-insensitive) under the parent
        Every --execute attempt is appended to /workspace/onboarding/state/cynet-write-audit.jsonl (override: env CYNET_WRITE_AUDIT).
  cynet_api.py get-site-token (--name NAME | --site-guid G) --instance ID     read-only: stores the site install token in
        /workspace/onboarding/state/secrets/<instance>-cynet-token (chmod 600). Prints only the path and the length, never the token.
Exit codes: 0 ok, 2 refused/failed a check, 3 configuration missing, 4 API error."""
import argparse, base64, datetime, json, os, pathlib, re, subprocess, sys, time, urllib.error, urllib.parse, urllib.request

HERE = pathlib.Path(__file__).resolve().parent
CFG = pathlib.Path(os.environ.get('CYNET_CONFIG_DIR') or '/home/box/.config/cynet')
AUDIT = pathlib.Path(os.environ.get('CYNET_WRITE_AUDIT') or '/workspace/onboarding/state/cynet-write-audit.jsonl')
SECRETS = pathlib.Path(os.environ.get('CYNET_SECRETS_DIR') or '/workspace/onboarding/state/secrets')
ATERA_CHECK = os.environ.get('ATERA_CHECK_PY') or '/workspace/onboarding/atera_check.py'
UA = 'AlphaCIS-onboarding-bot/1.0 (+cynet_api.py)'
STEP = 'nc-3.1'
GUID = r'[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}'
# The ONLY requests this tool can make. There is no DELETE/PUT anywhere.
ALLOWED = (('POST', re.compile(r'^/api/v2/login$')),
           ('POST', re.compile(rf'^/api/v2/sites/{GUID}$')),
           ('GET', re.compile(rf'^/api/v2/sites/{GUID}/all(\?[^\s]*)?$')),
           ('GET', re.compile(rf'^/api/v2/sites/{GUID}/(windows|mac|linux-rpm|linux-deb)/agent-script$')))
_TOKEN = {}


class Fail(SystemExit):
    def __init__(self, code, obj):
        print(json.dumps(obj, indent=1)); super().__init__(code)


def _read(name, required=True):
    p = CFG / name
    try: v = p.read_text().strip().splitlines()[0].strip()
    except (OSError, IndexError): v = ''
    if not v and required: raise Fail(3, {'error': 'missing_config', 'file': str(p)})
    return v


def base():
    return (_read('api_base', False) or 'https://us.api.cynet.com').rstrip('/')


def http(method, path, body=None, token=None, retries=3):
    """Whitelisted request. Returns (status, text). Secrets never leave this function except in the request itself."""
    if not any(m == method and rx.match(path) for m, rx in ALLOWED): raise SystemExit(f'refused: {method} {re.sub(GUID, "<guid>", path)} is not an allowed request')
    h = {'Accept': 'application/json', 'Content-Type': 'application/json', 'User-Agent': UA}
    if token: h['Authorization'] = 'Bearer ' + token
    data = json.dumps(body).encode() if body is not None else None
    last = (0, 'no response')
    for i in range(max(1, retries)):
        try:
            with urllib.request.urlopen(urllib.request.Request(base() + path, data=data, headers=h, method=method), timeout=60) as r:
                return r.status, r.read().decode('utf-8', 'replace')
        except urllib.error.HTTPError as e:
            txt = e.read().decode('utf-8', 'replace'); last = (e.code, txt)
            if not (e.code >= 500 or e.code == 429): return last
        except (urllib.error.URLError, TimeoutError, OSError) as e:
            last = (0, 'network error: ' + type(e).__name__)
        if i < retries - 1: time.sleep(2 * (i + 1))
    return last


def login():
    if 'v' in _TOKEN: return _TOKEN['v']
    s, t = http('POST', '/api/v2/login', {'accessKey': _read('access_key'), 'secretKey': _read('secret_key')})
    if s != 200: raise Fail(4, {'error': 'login_failed', 'http': s})      # body deliberately not echoed
    try: tok = json.loads(t)['access']
    except Exception: raise Fail(4, {'error': 'login_bad_response'})
    _TOKEN['v'] = tok; return tok


def token_minutes(tok):
    try:
        p = tok.split('.')[1]; p += '=' * (-len(p) % 4)
        return round((json.loads(base64.urlsafe_b64decode(p))['exp'] - time.time()) / 60)
    except Exception: return None


def api(method, path, body=None, retries=3):
    s, t = http(method, path, body, login(), retries)
    if s == 401:        # token may have expired: log in once more
        _TOKEN.clear(); s, t = http(method, path, body, login(), retries)
    return s, t


def parent_guid(A=None):
    g = (getattr(A, 'parent_guid', None) or os.environ.get('CYNET_PARENT_SITE_GUID') or _read('parent_site_guid', False)).strip()
    if not re.fullmatch(GUID, g):
        raise Fail(3, {'error': 'parent_site_guid_missing',
                       'why': 'Cynet does not expose the parent site GUID through the API. Add it (the GUID in the console URL of the "AlphaCIS Clients" site, or from Cynet Support) to ' + str(CFG / 'parent_site_guid') + ', or pass --parent-guid. Until then nc-3.1 stays browser-based.'})
    return g


def list_sites(parent, search=None):
    out, page = [], 1
    while True:
        q = {'page': page, 'pageSize': 100, 'orderBy': 'name'}
        if search: q['search'] = search
        s, t = api('GET', f'/api/v2/sites/{parent}/all?' + urllib.parse.urlencode(q))
        if s != 200: raise Fail(4, {'error': 'list_sites_failed', 'http': s, 'body': t[:200] if s != 403 else 'forbidden'})
        d = json.loads(t); out += d.get('items') or []
        if page >= (d.get('totalPages') or 1): return out
        page += 1


def slim(x): return {k: x.get(k) for k in ('guid', 'name', 'type', 'status', 'billingType')}


def exact_matches(name, sites):
    n = (name or '').strip().casefold()
    return [slim(x) for x in sites if (x.get('name') or '').strip().casefold() == n]


# ---------- onboarding / Atera reads (separate functions so tests can stub them) ----------
def atera_customer(cid):
    r = subprocess.run([sys.executable, ATERA_CHECK, 'customer', str(cid)], capture_output=True, text=True, timeout=120)
    if r.returncode != 0: raise Fail(2, {'error': 'atera_read_failed', 'detail': (r.stderr or r.stdout)[:200]})
    return json.loads(r.stdout)['customer']['CustomerName']


def onboarding(instance, step_id):
    """-> dict(customer_id, instance_name, approved, status, requester, policy). Read-only, through botctl."""
    sys.path.insert(0, str(HERE)); import botctl
    g = botctl.Graph(); i = botctl.instance(g, instance); s = botctl.step(g, instance, step_id)
    cid, state = botctl.atera_info(i); req = botctl.requester(i, s)
    return dict(customer_id=cid, atera_state=state, instance_name=i.get('Title'), approved=bool(s.get('Approved')), status=s.get('Status'),
                requester=req, policy=botctl.policy(req, g))


def audit(rec):
    rec = dict(rec, ts=datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds').replace('+00:00', 'Z'))
    AUDIT.parent.mkdir(parents=True, exist_ok=True)
    with open(AUDIT, 'a') as f: f.write(json.dumps(rec) + '\n')


def checks(A, parent):
    """All pre-write checks. Returns (result dict, problems list). Read-only."""
    res, bad = {'step': A.step, 'instance': A.instance, 'name': A.name}, []
    if A.step != STEP: bad.append(f'step {A.step} cannot authorize a Cynet site (only {STEP})')
    if not A.instance: bad.append('--instance is required')
    if bad: return res, bad
    ob = onboarding(A.instance, A.step)
    res.update(onboarding=ob['instance_name'], atera_customer_id=ob['customer_id'], requester=ob['requester'], policy=ob['policy'], approved_tick=ob['approved'], step_status=ob['status'])
    if not ob['customer_id']: bad.append(f'the onboarding has no Atera customer yet (state: {ob["atera_state"]}); finish nc-1.3 first')
    else:
        an = atera_customer(ob['customer_id']); res['atera_customer_name'] = an
        if A.name != an: bad.append(f'name {A.name!r} is not EXACTLY the Atera customer name {an!r}')
    src = 'tick' if ob['approved'] else ('auto-policy' if ob['policy'].get('ok') else None)
    res['approval_source'] = src
    if not src: bad.append('no approval: the step is not ticked in the app and the requester is not covered by the auto-approval policy (' + ob['policy'].get('why', '') + ')')
    if ob['status'] == 'done': bad.append('step is already done')
    sites = list_sites(parent); dup = exact_matches(A.name, sites)
    res['existing_sites'] = len(sites); res['duplicates'] = dup
    if dup: bad.append(f'a Cynet site named {dup[0]["name"]!r} already exists (guid {dup[0]["guid"]}); never create a duplicate')
    return res, bad


def cmd_create(A):
    parent = parent_guid(A)
    site = {'name': A.name, 'type': 'Site', 'billingType': A.billing_type, 'comment': 'Created by the onboarding bot (instance %s)' % A.instance,
            'contacts': ([{'name': A.contact_name or A.contact_email, 'email': A.contact_email}] if A.contact_email else [])}
    res, bad = checks(A, parent)
    req = {'method': 'POST', 'path': f'/api/v2/sites/{parent}', 'body': site}
    out = {'mode': 'EXECUTE' if A.execute else 'DRY RUN (nothing sent; add --execute to write)', 'request': req, 'checks': res, 'problems': bad}
    if bad:
        if A.execute: audit({'action': 'create-site', 'outcome': 'refused', 'name': A.name, 'instance': A.instance, 'step': A.step, 'problems': bad})
        raise Fail(2, dict(out, ok=False))
    if not A.execute: print(json.dumps(dict(out, ok=True), indent=1)); return 0
    s, t = api('POST', req['path'], site, retries=1)          # a create is never blindly retried: a retry could duplicate
    if s == 400 and 'createSiteInput' in t.lower():           # the published schema wraps the body; fall back only if the API says so
        if exact_matches(A.name, list_sites(parent)): s, t = 200, ''
        else: s, t = api('POST', req['path'], {'createSiteInput': site}, retries=1)
    if s >= 500 or s == 0:                                   # unknown outcome: look before reporting failure
        if exact_matches(A.name, list_sites(parent)): s = 200
    found = exact_matches(A.name, list_sites(parent)) if s == 200 else []
    rec = {'action': 'create-site', 'outcome': 'created' if found else 'failed', 'http': s, 'name': A.name, 'instance': A.instance, 'step': A.step,
           'approval_source': res.get('approval_source'), 'requester': res.get('requester'), 'atera_customer_id': res.get('atera_customer_id'),
           'site_guid': found[0]['guid'] if found else None, 'parent_guid': parent}
    if not found: rec['body'] = t[:200]
    audit(rec)
    if not found: raise Fail(4, dict(out, ok=False, http=s, body=t[:200]))
    print(json.dumps({'ok': True, 'created': found[0], 'audit': str(AUDIT)}, indent=1)); return 0


def cmd_token(A):
    guid = A.site_guid
    if not guid:
        m = exact_matches(A.name, list_sites(parent_guid(A))) if A.name else []
        if len(m) != 1: raise Fail(2, {'error': 'site_not_found' if not m else 'ambiguous', 'matches': len(m)})
        guid = m[0]['guid']
    if not re.fullmatch(GUID, guid): raise Fail(2, {'error': 'bad_site_guid'})
    if not re.fullmatch(r'[A-Za-z0-9._-]+', A.instance or ''): raise Fail(2, {'error': 'bad_instance_id'})
    s, t = api('GET', f'/api/v2/sites/{guid}/windows/agent-script')
    if s != 200: raise Fail(4, {'error': 'agent_script_failed', 'http': s})
    m = re.search(r'-tkn\s+(' + GUID + ')', t)
    if not m: raise Fail(4, {'error': 'token_not_found_in_agent_script'})
    SECRETS.mkdir(parents=True, exist_ok=True); os.chmod(SECRETS, 0o700)
    p = SECRETS / f'{A.instance}-cynet-token'
    fd = os.open(p, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, 'w') as f: f.write(m.group(1) + '\n')
    os.chmod(p, 0o600)
    print(json.dumps({'ok': True, 'stored': str(p), 'token_length': len(m.group(1)), 'printed': False,
                      'next': 'put it in the Atera customer field "Cynet Token" only; never in the app, notes or chat'}, indent=1)); return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--execute', action='store_true', help='leave dry-run (create-site only)')
    ap.add_argument('--parent-guid', default=None)
    sp = ap.add_subparsers(dest='cmd', required=True)
    sp.add_parser('auth-check'); sp.add_parser('list-sites')
    a = sp.add_parser('find-site'); a.add_argument('--name', required=True)
    a = sp.add_parser('create-site'); a.add_argument('--name', required=True); a.add_argument('--instance', required=True); a.add_argument('--step', required=True)
    a.add_argument('--contact-name', default=''); a.add_argument('--contact-email', default=''); a.add_argument('--billing-type', choices=['Client', 'TryAndBuy'], default='Client')
    a = sp.add_parser('get-site-token'); a.add_argument('--name', default=''); a.add_argument('--site-guid', default=''); a.add_argument('--instance', required=True)
    A = ap.parse_args(argv)
    if A.cmd == 'auth-check':
        print(json.dumps({'ok': True, 'token_valid_minutes': token_minutes(login()), 'api_base': base()})); return 0
    if A.cmd == 'list-sites':
        sites = list_sites(parent_guid(A)); print(json.dumps({'count': len(sites), 'sites': [slim(x) for x in sites]}, indent=1)); return 0
    if A.cmd == 'find-site':
        m = exact_matches(A.name, list_sites(parent_guid(A))); print(json.dumps({'found': bool(m), 'matches': m}, indent=1)); return 0
    if A.cmd == 'create-site': return cmd_create(A)
    if A.cmd == 'get-site-token': return cmd_token(A)


if __name__ == '__main__':
    sys.exit(main())
