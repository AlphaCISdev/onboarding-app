#!/usr/bin/env python3
"""cynet_api - guarded Cynet SaaS API helper for onboarding step nc-3.1 (create the client's Cynet GROUP, named exactly like the Atera customer). NEVER deletes. NEVER creates sites.

Existing clients live as GROUPS (Windows, same settings) inside the one site "AlphaCIS Clients" (Allen, Dec 3): new clients are set up the same way.
Cynet public API (SaaS V3, https://help.api.cynet.com). All calls use the JWT from POST /api/v2/login (Authorization: Bearer, ~20 min).
  Sites (API v2):   GET  /api/v2/sites/{tenantGuid}/all           list the tenant's sites (gives each site's guid and cynetId)
                    GET  /api/v2/sites/{siteGuid}/windows/agent-script[?groupName=NAME]   install command; holds the site token ("-tkn")
  Groups (client API, header client_id = the site's cynetId, here AlphaCIS Clients = 2464921):
                    GET  /api/settings/scangroups                   list groups (DbId, Name, PlatformType, settings)
                    POST /api/settings/scangroups                   Add Group, body {"Name": ..., "PlatformType": 1}   (1 Windows, 2 Linux, 3 Mac)
                    GET  /api/settings/scangroups/{id}/features     a group's protection settings (read-only; used to compare with a reference group)
                    GET  /api/hosts?LastSeen=YYYY-MM-DD hh:mm:ss    hosts of the site, each with ScanGroupInfo.ScanGroupName (endpoint count per group)
HOW AGENTS LAND IN THE RIGHT GROUP: the site token is shared by every client; the group comes from the install command's "-group64 <base64 of the group
name>" argument, which the agent-script endpoint adds when called with ?groupName=<existing group> (Atera push or manual MSI: use that command).
The tenant GUID is in /home/box/.config/cynet/parent_site_guid, the AlphaCIS Clients site GUID in clients_site_guid (or --parent-guid / --clients-guid,
env CYNET_PARENT_SITE_GUID / CYNET_CLIENTS_SITE_GUID). Credentials: /home/box/.config/cynet/access_key, secret_key, api_base (override dir: CYNET_CONFIG_DIR).
They and every token / install command are NEVER printed, logged, or put in an error message. A User-Agent is required (Cloudflare 403s without one).

Usage (global flags BEFORE the sub-command):
  cynet_api.py auth-check
  cynet_api.py list-sites                          read-only: the tenant's sites (names, guids)
  cynet_api.py list-groups                         read-only: groups of AlphaCIS Clients
  cynet_api.py find-group --name NAME              read-only: exact (case-insensitive) match
  cynet_api.py group-endpoint-count --name NAME    read-only: hosts whose group is NAME (used by botctl agent-rollout for nc-4.2)
  cynet_api.py group-hosts --name NAME             read-only: name, last seen, status for hosts in that group (no IPs)
  cynet_api.py [--execute] create-group --name NAME --instance ID --step nc-3.1
        DRY RUN by default. --execute needs ALL of: name EXACTLY equal to the Atera customer name (atera_check.py customer <id>, id = the onboarding's
        AteraCustomerId); step approval (Approved tick, or the auto-policy: requester on @alphacis.com / guest) read through botctl; no existing group
        with that name (exact, case-insensitive). Creates a Windows group in AlphaCIS Clients and compares its settings with a reference client group.
        If the API refuses (400/403/404/405...) nothing else is tried: exit 5 with needs_input and the exact console steps (never a site).
        Every --execute attempt is appended to /workspace/onboarding/state/cynet-write-audit.jsonl (override: env CYNET_WRITE_AUDIT).
  cynet_api.py get-site-token --instance ID        (not used by nc-3.1 any more: the install command carries the token) read-only: saves the AlphaCIS Clients site token to /workspace/onboarding/state/secrets/<instance>-cynet-token (0600)
  cynet_api.py get-install-script --group-name NAME --instance ID    read-only: saves the Windows install command that puts the agent in that group to
        /workspace/onboarding/state/secrets/<instance>-cynet-install (0600). Only the path is printed.
Exit codes: 0 ok, 2 refused/failed a check, 3 configuration missing, 4 API error, 5 needs_input (console fallback).
"""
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
           ('GET', re.compile(rf'^/api/v2/sites/{GUID}/all(\?[^\s]*)?$')),
           ('GET', re.compile(rf'^/api/v2/sites/{GUID}/(windows|mac|linux-rpm|linux-deb)/agent-script(\?[^\s]*)?$')),
           ('GET', re.compile(r'^/api/settings/scangroups$')),
           ('POST', re.compile(r'^/api/settings/scangroups$')),
           ('GET', re.compile(r'^/api/settings/scangroups/\d+/features$')),
           ('GET', re.compile(r'^/api/hosts\?LastSeen=[^\s]+$')))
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


def http(method, path, body=None, token=None, retries=3, headers=None):
    """Whitelisted request. Returns (status, text). Secrets never leave this function except in the request itself."""
    if not any(m == method and rx.match(path) for m, rx in ALLOWED): raise SystemExit(f'refused: {method} {re.sub(GUID, "<guid>", path)} is not an allowed request')
    h = {'Accept': 'application/json', 'Content-Type': 'application/json', 'User-Agent': UA}
    if token: h['Authorization'] = 'Bearer ' + token
    h.update(headers or {})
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


def api(method, path, body=None, retries=3, headers=None):
    s, t = http(method, path, body, login(), retries, headers)
    if s == 401:        # token may have expired: log in once more
        _TOKEN.clear(); s, t = http(method, path, body, login(), retries, headers)
    return s, t


def _guid(A, attr, env, fname, what):
    g = (getattr(A, attr, None) or os.environ.get(env) or _read(fname, False)).strip()
    if not re.fullmatch(GUID, g):
        raise Fail(3, {'error': fname + '_missing', 'why': f'{what} is not configured: put its GUID in {CFG / fname} (or pass --{attr.replace("_", "-")}).'})
    return g


def tenant_guid(A=None): return _guid(A, 'parent_guid', 'CYNET_PARENT_SITE_GUID', 'parent_site_guid', 'The Cynet tenant GUID')
def clients_guid(A=None): return _guid(A, 'clients_guid', 'CYNET_CLIENTS_SITE_GUID', 'clients_site_guid', 'The AlphaCIS Clients site GUID')


def list_sites(parent):
    out, page = [], 1
    while True:
        s, t = api('GET', f'/api/v2/sites/{parent}/all?' + urllib.parse.urlencode({'page': page, 'pageSize': 100, 'orderBy': 'name'}))
        if s != 200: raise Fail(4, {'error': 'list_sites_failed', 'http': s, 'hint': 'the tenant GUID is the parent; a child site GUID gives 403'})
        d = json.loads(t); out += d.get('items') or []
        if page >= (d.get('totalPages') or 1): return out
        page += 1


def clients_site(A):
    """The AlphaCIS Clients site (guid + cynetId), read from the tenant's site list."""
    g = clients_guid(A)
    m = [x for x in list_sites(tenant_guid(A)) if (x.get('guid') or '').lower() == g.lower()]
    if not m or not m[0].get('cynetId'): raise Fail(3, {'error': 'clients_site_not_in_tenant', 'guid': g})
    return m[0]


def gapi(method, path, A, body=None, retries=3):
    """Client-API call (groups, hosts): needs the header client_id = the AlphaCIS Clients site's cynetId."""
    return api(method, path, body, retries, {'client_id': str(clients_site(A)['cynetId'])})


def list_groups(A):
    s, t = gapi('GET', '/api/settings/scangroups', A)
    if s != 200: raise Fail(4, {'error': 'list_groups_failed', 'http': s})
    return json.loads(t)


def gslim(x): return {'id': x.get('DbId'), 'name': x.get('Name'), 'platform': {1: 'Windows', 2: 'Linux', 3: 'Mac'}.get(x.get('PlatformType'), x.get('PlatformType')), 'description': x.get('Description')}
def slim(x): return {k: x.get(k) for k in ('guid', 'name', 'type', 'status', 'billingType')}


def _eq(a, b): return (a or '').strip().casefold() == (b or '').strip().casefold() and bool((a or '').strip())
def exact_matches(name, items, key='name'): return [x for x in items if _eq(x.get(key), name)]


def hosts(A):
    s, t = gapi('GET', '/api/hosts?LastSeen=' + urllib.parse.quote('2000-01-01 00:00:00'), A)
    if s != 200: raise Fail(4, {'error': 'hosts_failed', 'http': s})
    return json.loads(t).get('Entities') or []


def group_endpoint_count(name, A=None):
    """Hosts in the AlphaCIS Clients group named `name` (exact, case-insensitive); None when the group does not exist."""
    A = A or argparse.Namespace(parent_guid=None, clients_guid=None)
    if not exact_matches(name, list_groups(A), 'Name'): return None
    return sum(1 for h in hosts(A) if _eq((h.get('ScanGroupInfo') or {}).get('ScanGroupName'), name))


def _host_name(h):
    return (h.get('HostName') or h.get('Name') or h.get('Hostname') or h.get('hostName') or '').strip()


def _host_last_seen(h):
    return (h.get('LastSeen') or h.get('LastSeenUtc') or h.get('lastSeen') or h.get('LastSeenDate')
            or h.get('LastScanUTC') or h.get('LastScan') or h.get('LastUpdate') or h.get('DateIn') or None)


def _plain(v):
    """String status only. Cynet State is often a dict ({IsPaused}), which must not be stored."""
    if v is None or isinstance(v, (dict, list)):
        return None
    s = str(v).strip()
    return s or None


def _host_status(h):
    for k in ('Status', 'HostStatus'):
        t = _plain(h.get(k))
        if t: return t
    st = h.get('State')
    if isinstance(st, dict):
        return 'Paused' if st.get('IsPaused') is True else None
    t = _plain(st)
    if t: return t
    if h.get('Online') is True: return 'Online'
    if h.get('Online') is False: return 'Offline'
    return None


def slim_host(h):
    """Safe host summary for the onboarding guide: name, last seen, status. Never includes IPs, tokens, or ids."""
    return {'name': _host_name(h), 'last_seen': _host_last_seen(h), 'status': _host_status(h)}


def group_hosts(name, A=None):
    """Hosts in the AlphaCIS Clients group named `name` (exact, case-insensitive); None when the group does not exist.
    Each item is {name, last_seen, status}. Never includes IPs, tokens, or ids."""
    A = A or argparse.Namespace(parent_guid=None, clients_guid=None)
    if not exact_matches(name, list_groups(A), 'Name'): return None
    return [slim_host(h) for h in hosts(A) if _eq((h.get('ScanGroupInfo') or {}).get('ScanGroupName'), name)]


def endpoint_count(name):      # the name botctl agent-rollout looks for
    try: return group_endpoint_count(name)
    except SystemExit: return None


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



def approved_group_name(instance, atera_name):
    """The group name this onboarding may use: the approved Cynet-safe override stored on the instance (botctl cynet-group-name --set), else the exact Atera name."""
    try:
        sys.path.insert(0, str(HERE)); import botctl
        i = botctl.instance(botctl.Graph(), instance)
        return botctl.cynet_group_name(i, atera_name)
    except (Exception, SystemExit):
        return atera_name


def instance_group_name(instance):
    """Group name for an instance, from its Atera customer (read-only)."""
    ob = onboarding(instance, STEP)
    if not ob['customer_id']: raise Fail(2, {'error': 'no_atera_customer', 'instance': instance})
    return approved_group_name(instance, atera_customer(ob['customer_id']))

def audit(rec):
    rec = dict(rec, ts=datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds').replace('+00:00', 'Z'))
    AUDIT.parent.mkdir(parents=True, exist_ok=True)
    with open(AUDIT, 'a') as f: f.write(json.dumps(rec) + '\n')


def console_steps(name):
    return ('In the Cynet console, open the site "AlphaCIS Clients" > Settings > Groups > Add. Name = "%s" (exactly the Atera customer name), '
            'Operating System = Windows, "EPP Best Practice" = Yes. Save, then re-queue this step.' % name)


def checks(A):
    """All pre-write checks. Returns (result dict, problems list). Read-only."""
    res, bad = {'step': A.step, 'instance': A.instance, 'name': A.name}, []
    if A.step != STEP: bad.append(f'step {A.step} cannot authorize a Cynet group (only {STEP})')
    if not A.instance: bad.append('--instance is required')
    if bad: return res, bad
    ob = onboarding(A.instance, A.step)
    res.update(onboarding=ob['instance_name'], atera_customer_id=ob['customer_id'], requester=ob['requester'], policy=ob['policy'], approved_tick=ob['approved'], step_status=ob['status'])
    if not ob['customer_id']: bad.append(f'the onboarding has no Atera customer yet (state: {ob["atera_state"]}); finish nc-1.3 first')
    else:
        an = atera_customer(ob['customer_id']); res['atera_customer_name'] = an
        want = approved_group_name(A.instance, an)
        res['expected_group_name'] = want
        if want != an: res['group_name_override'] = want
        if A.name != want:
            bad.append(f'name {A.name!r} is not EXACTLY the Atera customer name {an!r}' if want == an else
                       f'name {A.name!r} is not the approved Cynet group name {want!r} for this client (Atera customer {an!r})')
    src = 'tick' if ob['approved'] else ('auto-policy' if ob['policy'].get('ok') else None)
    res['approval_source'] = src
    if not src: bad.append('no approval: the step is not ticked in the app and the requester is not covered by the auto-approval policy (' + ob['policy'].get('why', '') + ')')
    if ob['status'] == 'done': bad.append('step is already done')
    groups = list_groups(A); dup = exact_matches(A.name, groups, 'Name')
    res['existing_groups'] = len(groups); res['duplicates'] = [gslim(x) for x in dup]
    if dup: bad.append(f'a Cynet group named {dup[0]["Name"]!r} already exists (id {dup[0]["DbId"]}); never create a duplicate')
    return res, bad


REF_SKIP = ('DbId', 'Name', 'Timestamp', 'Description', 'ScannedByAgent')


def settings_diff(A, new_id, groups):
    """Compare the new group's protection settings with a reference client group (the first of MEM / Buckhead America / Carlisle that exists). Read-only."""
    ref = next((x for n in ('MEM', 'Buckhead America', 'Carlisle') for x in groups if x.get('Name') == n), None)
    if not ref: return {'reference': None, 'differences': None}
    def feat(i):
        s, t = gapi('GET', f'/api/settings/scangroups/{i}/features', A)
        return json.loads(t) if s == 200 else None
    a, b = feat(new_id), feat(ref['DbId'])
    if a is None or b is None: return {'reference': ref['Name'], 'differences': None}
    return {'reference': ref['Name'], 'differences': sorted(k for k in set(a) | set(b) if k not in REF_SKIP and a.get(k) != b.get(k))}


def cmd_create(A):
    res, bad = checks(A)
    req = {'method': 'POST', 'path': '/api/settings/scangroups', 'header': 'client_id = cynetId of AlphaCIS Clients', 'body': {'Name': A.name, 'PlatformType': 1}}
    out = {'mode': 'EXECUTE' if A.execute else 'DRY RUN (nothing sent; add --execute to write)', 'request': req, 'checks': res, 'problems': bad,
           'console_fallback': console_steps(A.name)}
    if bad:
        if A.execute: audit({'action': 'create-group', 'outcome': 'refused', 'name': A.name, 'instance': A.instance, 'step': A.step, 'problems': bad})
        raise Fail(2, dict(out, ok=False))
    if not A.execute: print(json.dumps(dict(out, ok=True), indent=1)); return 0
    s, t = gapi('POST', req['path'], A, req['body'], retries=1)       # never blindly retried: a retry could duplicate
    groups = list_groups(A) if s != 0 else []
    found = exact_matches(A.name, groups, 'Name')
    rec = {'action': 'create-group', 'outcome': 'created' if found else 'failed', 'http': s, 'name': A.name, 'instance': A.instance, 'step': A.step,
           'approval_source': res.get('approval_source'), 'requester': res.get('requester'), 'atera_customer_id': res.get('atera_customer_id'),
           'group_id': found[0]['DbId'] if found else None}
    if not found: rec['body'] = t[:200]
    audit(rec)
    if not found:
        raise Fail(5, {'needs_input': True, 'ok': False, 'reason': f'Cynet API did not create the group (http {s}); no site was created', 'console_steps': console_steps(A.name)})
    d = settings_diff(A, found[0]['DbId'], groups)
    print(json.dumps({'ok': True, 'created': gslim(found[0]), 'settings_vs_reference_group': d, 'audit': str(AUDIT),
                      'note': 'If differences are listed, or "EPP Best Practice" cannot be confirmed here, check the group in the console.'}, indent=1)); return 0


def _store(A, suffix, text):
    if not re.fullmatch(r'[A-Za-z0-9._-]+', A.instance or ''): raise Fail(2, {'error': 'bad_instance_id'})
    SECRETS.mkdir(parents=True, exist_ok=True); os.chmod(SECRETS, 0o700)
    p = SECRETS / f'{A.instance}-{suffix}'
    fd = os.open(p, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, 'w') as f: f.write(text.rstrip('\n') + '\n')
    os.chmod(p, 0o600); return p


def agent_script(A, group=None):
    site = clients_guid(A)
    q = '?' + urllib.parse.urlencode({'groupName': group}) if group else ''
    s, t = api('GET', f'/api/v2/sites/{site}/windows/agent-script{q}')
    if s != 200: raise Fail(4, {'error': 'agent_script_failed', 'http': s})
    return t


def cmd_token(A):
    m = re.search(r'-tkn\s+(' + GUID + ')', agent_script(A))
    if not m: raise Fail(4, {'error': 'token_not_found_in_agent_script'})
    p = _store(A, 'cynet-token', m.group(1))
    print(json.dumps({'ok': True, 'stored': str(p), 'token_length': len(m.group(1)), 'printed': False, 'scope': 'AlphaCIS Clients site (shared by every client group)',
                      'next': 'NOT needed: the per-group install command carries the token and group. Never put it in the app, notes, chat or an Atera field'}, indent=1)); return 0


def script_path(instance):
    if not re.fullmatch(r'[A-Za-z0-9._-]+', instance or ''): raise Fail(2, {'error': 'bad_instance_id'})
    return SECRETS / f'{instance}-cynet-install'


def ensure_install_script(A, group_name, instance):
    """Generate the per-group Windows install command (carries the site token and the group, base64 in -group64) into the box-only secrets file.
    Returns (path, group_id). Never prints the command. Needs only the group to exist; the Atera 'Cynet Token' field is NOT used."""
    ex = exact_matches(group_name, list_groups(A), 'Name')
    if not ex: raise Fail(2, {'error': 'group_not_found', 'name': group_name})
    t = agent_script(A, group_name)
    m = re.search(r'-group64\s+(\S+?)[\s"`]', t)
    ok = bool(m) and base64.b64decode(m.group(1) + '=' * (-len(m.group(1)) % 4)).decode('utf-8', 'replace') == group_name
    if not ok: raise Fail(4, {'error': 'group_argument_missing_in_script'})
    class _A: pass
    B = _A(); B.instance = instance
    return _store(B, 'cynet-install', t), ex[0]['DbId']


def cmd_script(A):
    want = instance_group_name(A.instance)   # the approved Cynet-safe override, else the exact Atera customer name
    if A.group_name not in (want,):
        # tolerate the caller passing the Atera name when an override exists; refuse any other name
        if approved_group_name(A.instance, A.group_name) != want or want == A.group_name:
            raise Fail(2, {'error': 'name_mismatch', 'expected_group_name': want})
    p, gid = ensure_install_script(A, want, A.instance)
    print(json.dumps({'ok': True, 'stored': str(p), 'group': want, 'group_id': gid, 'group_argument_verified': True, 'printed': False}, indent=1)); return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--execute', action='store_true', help='leave dry-run (create-group only)')
    ap.add_argument('--parent-guid', default=None, help='tenant GUID'); ap.add_argument('--clients-guid', default=None, help='AlphaCIS Clients site GUID')
    sp = ap.add_subparsers(dest='cmd', required=True)
    sp.add_parser('auth-check'); sp.add_parser('list-sites'); sp.add_parser('list-groups')
    a = sp.add_parser('find-group'); a.add_argument('--name', default=None, help='group name (or give --instance to use the client\'s approved group name)'); a.add_argument('--instance', default=None)
    a = sp.add_parser('group-endpoint-count'); a.add_argument('--name', default=None, help='group name (or give --instance to use the client\'s approved group name)'); a.add_argument('--instance', default=None)
    a = sp.add_parser('group-hosts'); a.add_argument('--name', default=None, help='group name (or give --instance to use the client\'s approved group name)'); a.add_argument('--instance', default=None)
    a = sp.add_parser('create-group'); a.add_argument('--name', required=True); a.add_argument('--instance', required=True); a.add_argument('--step', required=True)
    a = sp.add_parser('get-site-token'); a.add_argument('--instance', required=True)
    a = sp.add_parser('get-install-script'); a.add_argument('--group-name', required=True); a.add_argument('--instance', required=True)
    A = ap.parse_args(argv)
    if A.cmd in ('find-group', 'group-endpoint-count', 'group-hosts'):
        if not A.name and not A.instance: ap.error('--name or --instance is required')
        if A.instance:
            gn = instance_group_name(A.instance)
            if A.name and A.name != gn: print(json.dumps({'ok': False, 'error': 'name_mismatch', 'expected_group_name': gn})); return 2
            A.name = gn
    if A.cmd == 'auth-check':
        print(json.dumps({'ok': True, 'token_valid_minutes': token_minutes(login()), 'api_base': base()})); return 0
    if A.cmd == 'list-sites':
        sites = list_sites(tenant_guid(A)); print(json.dumps({'count': len(sites), 'sites': [slim(x) for x in sites]}, indent=1)); return 0
    if A.cmd == 'list-groups':
        g = list_groups(A); print(json.dumps({'site': 'AlphaCIS Clients', 'count': len(g), 'groups': [gslim(x) for x in g]}, indent=1)); return 0
    if A.cmd == 'find-group':
        m = exact_matches(A.name, list_groups(A), 'Name'); print(json.dumps({'found': bool(m), 'matches': [gslim(x) for x in m]}, indent=1)); return 0
    if A.cmd == 'group-endpoint-count':
        n = group_endpoint_count(A.name, A); print(json.dumps({'group': A.name, 'found': n is not None, 'endpoint_count': n}, indent=1)); return 0
    if A.cmd == 'group-hosts':
        hs = group_hosts(A.name, A)
        print(json.dumps({'group': A.name, 'found': hs is not None, 'count': None if hs is None else len(hs), 'hosts': hs or []}, indent=1)); return 0
    if A.cmd == 'create-group': return cmd_create(A)
    if A.cmd == 'get-site-token': return cmd_token(A)
    if A.cmd == 'get-install-script': return cmd_script(A)


if __name__ == '__main__':
    sys.exit(main())
