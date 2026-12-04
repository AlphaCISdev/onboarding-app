#!/usr/bin/env python3
"""atera_ticket - the Atera onboarding ticket for a new client (Allen, 2026-12-03: "when a new client is added please create a new
ticket in atera for onboarding that client and keep that ticket updated as steps complete").

What it does (driven by `botctl.py ticket-sync [instance]`, which auto-queue also calls on every pass):
  * creates ONE ticket 'Onboarding - <Client name>' on the instance's Atera customer, once the customer exists;
  * posts an INTERNAL (technician-only) comment each time a step changes status;
  * resolves the ticket, with a final summary comment, when every step is Done or N/A (and reopens it if a step is reopened).

WHERE THE TICKET GOES (Allen, t154u / t155u): the ticket is filed under the company's OWN Atera customer, not under the new client:
    Alpha CIS    -> customer #10 ALPHACIS, contact allen@alphacis.com (always Allen)
    Best Fit IT  -> customer #263 Best Fit IT, contact daniel@bestfitit.com (Daniel Shaffer)
The company ('Company / brand') is stored on the instance: a note line 'Company / brand: Alpha CIS|Best Fit IT' (latest wins, default Alpha CIS).

NEVER EMAIL THE CLIENT (hard rules, enforced here and covered by the unit tests):
  * every comment is sent with TechnicianCommentDetails.IsInternal = true (Atera never emails internal notes);
  * Atera has no CustomerID on POST /tickets: the customer comes from the requester (EndUserID). The requester is ALWAYS the brand's
    own staff contact above, looked up on the brand's customer. A client's contact is never used, and the ticket is never created with
    EndUserEmail/EndUserFirstName (Atera would create a contact somewhere we do not control). If the contact is missing the sync waits and
    says so (action waiting_internal_contact).
  * Atera notifications are Ticket Automation Rules in Admin; this tool does not read or change them (Allen's rule). The only person a rule
    that mails the requester can reach is that staff contact.

Writes are limited to POST /tickets, POST /tickets/{id} (status only) and POST /tickets/{id}/comments. No DELETE, no PUT, no other path.
The Atera key comes from /workspace/onboarding/atera_check.py and is never printed or logged. Every write is appended to the audit log
(ATERA_TICKET_AUDIT, default /workspace/onboarding/state/atera-ticket-audit.jsonl) without any token.

State lives on the onboarding instance (SharePoint Notes), in one note:
    [<ts> Grok Bot] Atera onboarding ticket: #<id> (<ticket number>) <url>
    ticket-sync state: v1 id=<id> cust=<customer id> resolved=0|1 nc-1.1=t nc-1.2=d ...       (t todo, i in progress, n needs input, p partial, d done, s N/A)
The first line is what the guide header shows. The second line is the last-synced status of every step; it is rewritten in place.

Env: ONB_ATERA_TICKETS=off disables everything. ONB_TICKET_TECH_ID (technician id for the ticket and the comments, default 2),
ONB_TICKET_SKIP (instance ids to skip, default grok-test-g425x), ONB_TICKET_INTERNAL_DOMAINS (default alphacis.com,bestfitit.com).
ONB_RESOLVE_TICKET_ON_REMOVE (default off): when on, a client removed from the tool gets an internal note on its Atera
onboarding ticket ('Removed from the onboarding tool by <who> on <date>. Ticket resolved.') and the ticket is set to Resolved.
The local ticket map (ONB_TICKET_MAP, default /workspace/onboarding/state/ticket-map.json) is maintained either way.
"""
import datetime, importlib.util, json, os, pathlib, re, urllib.error, urllib.request
from zoneinfo import ZoneInfo

GUIDE_URL = 'https://alphacisdev.github.io/onboarding-app/'
TICKET_URL = 'https://app.atera.com/#/ticket/{id}'
AUDIT = pathlib.Path(os.environ.get('ATERA_TICKET_AUDIT') or '/workspace/onboarding/state/atera-ticket-audit.jsonl')
BRANDS = {   # company -> (Atera customer the ticket is filed under, staff contact e-mail on that customer)
    'Alpha CIS': (10, 'allen@alphacis.com'),
    'Best Fit IT': (263, 'daniel@bestfitit.com'),
}
DEFAULT_BRAND = 'Alpha CIS'
BRAND_RE = re.compile(r'Company / brand:\s*(Alpha CIS|Best Fit IT)\b', re.I)
DEFAULT_TECH_ID = 2
WRITE_PATHS = (re.compile(r'^/tickets$'), re.compile(r'^/tickets/\d+$'), re.compile(r'^/tickets/\d+/comments$'))
TICKET_FIELDS = {'TicketPriority': 'Medium', 'TicketImpact': 'NoImpact', 'TicketType': 'Request', 'TicketStatus': 'Open'}

CODE = {'todo': 't', 'in_progress': 'i', 'needs_input': 'n', 'partial': 'p', 'done': 'd', 'skipped': 's'}
WORD = {'t': 'To do', 'i': 'In progress', 'n': 'Needs input', 'p': 'Partial', 'd': 'Done', 's': 'N/A'}
LABEL = {'d': 'Done', 's': 'Marked N/A', 'p': 'Partial', 'n': 'Needs input', 'reopen': 'Reopened'}
DONE_CODES = ('d', 's')


def enabled(): return (os.environ.get('ONB_ATERA_TICKETS') or 'on').strip().lower() not in ('off', '0', 'no', 'false')
def skip_ids(): return {x.strip() for x in (os.environ.get('ONB_TICKET_SKIP') or 'grok-test-g425x').split(',') if x.strip()}
def internal_domains(): return [x.strip().lower() for x in (os.environ.get('ONB_TICKET_INTERNAL_DOMAINS') or 'alphacis.com,bestfitit.com').split(',') if x.strip()]


def brand_of(notes):
    """'Alpha CIS' or 'Best Fit IT' from the latest 'Company / brand:' line in the instance notes (default Alpha CIS)."""
    last = DEFAULT_BRAND
    for m in BRAND_RE.finditer(notes or ''):
        last = next(b for b in BRANDS if b.lower() == m.group(1).lower())
    return last
def tech_id(): return int(os.environ.get('ONB_TICKET_TECH_ID') or DEFAULT_TECH_ID)


def is_internal_email(e):
    e = (e or '').strip().lower()
    return bool(re.match(r'^[^@\s]+@[^@\s]+\.[^@\s]+$', e)) and e.rsplit('@', 1)[-1] in internal_domains()


def code_of(status): return CODE.get((status or 'todo').strip(), 't')


# ---------- Atera HTTP (GET anything; POST only the three ticket paths; key never printed) ----------
def _atera_check():
    spec = importlib.util.spec_from_file_location('atera_check', '/workspace/onboarding/atera_check.py')
    m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m); return m


def live_request(method, path, body=None):
    if method == 'GET': pass
    elif method == 'POST' and any(p.match(path) for p in WRITE_PATHS): pass
    else: raise RuntimeError(f'refused: {method} {path} is not an allowed ticket request')
    ac = _atera_check(); t, legacy = ac.token()
    base = 'https://app.atera.com/api/v3' if legacy else 'https://api.atera.com/api/v3'
    h = {'Accept': 'application/json', 'Content-Type': 'application/json'}
    h.update({'X-API-KEY': t} if legacy else {'Authorization': f'Bearer {t}'})
    req = urllib.request.Request(base + path, data=json.dumps(body).encode() if body is not None else None, headers=h, method=method)
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            txt = r.read().decode() or 'null'; return r.status, json.loads(txt)
    except urllib.error.HTTPError as e:
        raise RuntimeError(f'Atera API error {e.code} on {method} {path}: {e.read().decode()[:300]}')


class Atera:
    """request(method, path, body) -> (status, json). dry_run: GETs go through, POSTs are recorded in .sent and never sent."""
    def __init__(self, request=None, dry_run=False, audit=True):
        self.request = request or live_request; self.dry_run = dry_run; self.audit = audit; self.sent = []; self._contacts = {}

    def get(self, path): return self.request('GET', path)[1]

    def paged(self, path):
        out, page = [], 1
        while True:
            d = self.get(f'{path}{"&" if "?" in path else "?"}page={page}&itemsInPage=50')
            out += d.get('items', [])
            if page >= (d.get('totalPages') or 1): return out
            page += 1

    def post(self, path, body, note=''):
        if not any(p.match(path) for p in WRITE_PATHS): raise RuntimeError(f'refused: POST {path}')
        rec = {'method': 'POST', 'path': path, 'body': body}
        self.sent.append(rec)
        if self.dry_run: return {'dry_run': True}
        _, j = self.request('POST', path, body)
        if self.audit: _audit({'ts': _now(), 'method': 'POST', 'path': path, 'note': note, 'body': _audit_body(body), 'response': j if isinstance(j, dict) else None})
        return j

    def contacts_of(self, cid, ttl=600):   # /contacts has no usable customer filter: read all pages, keep this customer's (cached 10 min)
        import time
        hit = self._contacts.get(cid)
        if not hit or time.time() - hit[0] > ttl:
            self._contacts[cid] = (time.time(), [c for c in self.paged('/contacts') if c.get('CustomerID') == int(cid)])
        return self._contacts[cid][1]


def _now(): return datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds').replace('+00:00', 'Z')


def _audit_body(b):
    if isinstance(b, dict) and 'Description' in b: return dict(b, Description=b['Description'][:200] + '...')
    return b


def _audit(rec):
    try:
        AUDIT.parent.mkdir(parents=True, exist_ok=True)
        with AUDIT.open('a') as f: f.write(json.dumps(rec, default=str) + '\n')
    except OSError: pass


# ---------- text: scrub, comment, description ----------
SECRET_WORDS = re.compile(r'pass(word|wd|phrase)|secret|token|api[\s_-]?key|\bmfa\b|\botp\b|one[\s-]time|\b2fa\b|credential|private key|bearer|authenticator|recovery code', re.I)
LONG_TOKEN = re.compile(r'\b(?=[A-Za-z0-9_\-]*\d)(?=[A-Za-z0-9_\-]*[A-Za-z])[A-Za-z0-9_\-]{28,}\b')
PHONE = re.compile(r'\(?\b\d{3}\)?[\s.-]\d{3}[\s.-]\d{4}\b')


def scrub(text, limit=300):
    """Keep a short, secret-free summary of a step result: drop any sentence that mentions a secret-ish word, hide long
    token-looking strings and phone numbers (rule: no secrets / passwords / phones in the ticket; invoice amounts are fine)."""
    t = re.sub(r'\s+', ' ', str(text or '')).strip()
    if not t: return ''
    parts = re.split(r'(?<=[.!?])\s+', t)
    kept = [p for p in parts if not SECRET_WORDS.search(p)]
    t = ' '.join(kept)
    t = LONG_TOKEN.sub('[hidden]', t); t = PHONE.sub('[phone hidden]', t)
    return (t[:limit - 1].rstrip() + '…') if len(t) > limit else t


def format_comment(n, total, title, code, who, result=''):
    """'[Step 7/25] Create the first invoice as a draft: Done by Grok Bot' (+ a short, scrubbed Result line)."""
    line = f'[Step {n}/{total}] {title}: {LABEL[code]} by {who or "Grok Bot"}'
    r = scrub(result) if code in ('d', 'p', 'n') else ''
    return line + (f'\nResult: {r}' if r else '')


def ticket_title(name): return f'Onboarding - {re.sub(chr(10), " ", name or "").strip()}'


def build_description(iid, name, cid, rows, brand=DEFAULT_BRAND):
    """Internal description: guide link and the step list with its current status. rows: ordered dicts (sid, title, code, owner)."""
    out = ['INTERNAL ONBOARDING TICKET - technician use only. Do not reply to the requester and do not email the client.',
           f'Client: {name} (Atera customer #{cid})  -  Company: {brand}',
           f'Guide: {GUIDE_URL}#{iid}   (all clients: {GUIDE_URL})',
           'Grok Bot adds an internal note here whenever a step changes status. The ticket is resolved when every step is Done or N/A.',
           '', f'Steps ({len(rows)}):']
    out += [f'{n}. {r["title"]} - {r.get("owner") or "Team"} - {WORD[r["code"]]}' for n, r in enumerate(rows, 1)]
    return '\n'.join(out)


def build_create_payload(iid, name, cid, rows, end_user_id, technician_id, brand=DEFAULT_BRAND):
    return dict(TicketTitle=ticket_title(name), Description=build_description(iid, name, cid, rows, brand), **TICKET_FIELDS,
                EndUserID=int(end_user_id), TechnicianContactID=int(technician_id))


def build_comment_payload(text, technician_id):
    """Technician-only note. IsInternal is always true; there is no code path that builds a public comment."""
    return {'CommentText': text, 'TechnicianCommentDetails': {'TechnicianId': int(technician_id), 'IsInternal': True}}


def build_final_summary(name, rows, reason='every step is Done or N/A'):
    done = [r for r in rows if r['code'] == 'd']; na = [r for r in rows if r['code'] == 's']
    out = [f'Onboarding complete for {name}: {len(rows)} steps, {len(done)} done, {len(na)} N/A ({reason}). Resolving this ticket.']
    if na: out.append('N/A steps: ' + '; '.join(r['title'] for r in na))
    return '\n'.join(out)


# ---------- state note ----------
HEAD_RE = re.compile(r'Atera onboarding ticket:\s*#(\d+)(?:\s*\(([^)]*)\))?')
STATE_RE = re.compile(r'^ticket-sync state: v1 (.*)$', re.M)


def parse_state(notes):
    """Last-synced state from the instance Notes, or None when no ticket was recorded."""
    notes = notes or ''
    h = HEAD_RE.search(notes)
    if not h: return None
    st = {'id': int(h.group(1)), 'number': h.group(2) or '', 'cust': None, 'resolved': False, 'steps': {}}
    m = STATE_RE.search(notes)
    if m:
        for tok in m.group(1).split():
            k, _, v = tok.partition('=')
            if k == 'id' and v.isdigit(): st['id'] = int(v)
            elif k == 'cust' and v.isdigit(): st['cust'] = int(v)
            elif k == 'resolved': st['resolved'] = v == '1'
            elif v in WORD: st['steps'][k] = v
    return st


def state_line(st):
    return 'ticket-sync state: v1 ' + ' '.join([f'id={st["id"]}', f'cust={st["cust"]}', f'resolved={1 if st["resolved"] else 0}'] + [f'{k}={v}' for k, v in st['steps'].items()])


def head_line(st): return f'Atera onboarding ticket: #{st["id"]}' + (f' ({st["number"]})' if st.get('number') else '') + ' ' + TICKET_URL.format(id=st['id'])


def write_state(notes, st, ts, who='Grok Bot'):
    """Notes with the state recorded: the state line is replaced in place; a new note is appended the first time."""
    notes = notes or ''
    if HEAD_RE.search(notes):
        if STATE_RE.search(notes): return STATE_RE.sub(lambda m: state_line(st), notes, count=1)
        return (notes.rstrip() + '\n' + state_line(st)).strip()
    return (notes.rstrip() + '\n\n' + f'[{ts} {who}] {head_line(st)}\n{state_line(st)}').strip()


# ---------- diff ----------
def diff_steps(prev, rows):
    """Comments owed since the last sync. prev: {sid: code}. rows: ordered dicts (sid, title, code, who, result, n, total).
    A comment is owed when a step becomes done / N/A / partial / needs input, or goes back to todo / in progress after being
    done / N/A / partial (Reopened). Everything else (a new row that is still todo, todo <-> in progress, needs input -> resumed)
    only updates the stored state."""
    out = []
    for r in rows:
        old, new = prev.get(r['sid']), r['code']
        if old == new: continue
        if new in ('d', 's', 'p', 'n'): kind = new
        elif new in ('t', 'i') and old in ('d', 's', 'p'): kind = 'reopen'
        else: continue
        out.append({'sid': r['sid'], 'old': old, 'new': new, 'kind': kind, 'n': r['n'],
                    'text': format_comment(r['n'], r['total'], r['title'], kind, r.get('who'), r.get('result'))})
    return out


def all_complete(rows): return bool(rows) and all(r['code'] in DONE_CODES for r in rows)


# ---------- the sync ----------
def find_requester(at, brand):
    """The brand's staff contact ON THE BRAND'S CUSTOMER (Alpha CIS: Allen on #10; Best Fit IT: Daniel on #263). Nobody else qualifies."""
    tcid, want = BRANDS[brand]
    if not is_internal_email(want): return None, f'{want} is not on an internal domain; refusing'
    for c in at.contacts_of(tcid):
        if (c.get('Email') or '').strip().lower() == want and not c.get('Archived') and c.get('CustomerID') == tcid:
            return c, ''
    return None, f'no contact {want} on Atera customer #{tcid} ({brand})'


def _parse_iso(t):
    try: return datetime.datetime.fromisoformat(str(t).replace('Z', '+00:00'))
    except ValueError: return None


def find_existing(at, tcid, title, since=None):
    """Adopt a ticket that already has this exact title on this customer and was created after the onboarding began (a crash between
    create and saving the state must not make a second ticket; an older client's ticket with the same name must not be adopted)."""
    since = _parse_iso(since) if since else None
    for t in at.paged(f'/tickets?customerId={int(tcid)}'):
        if t.get('CustomerID') != int(tcid) or (t.get('TicketTitle') or '').strip().casefold() != title.casefold() or t.get('TicketStatus') == 'Deleted': continue
        made = _parse_iso(t.get('TicketCreatedDate'))
        if since and made and made < since - datetime.timedelta(minutes=2): continue
        return t
    return None


def sync_instance(at, inst, rows, save_state):
    """One onboarding. inst: {iid, name, cid (the client's Atera customer), brand, notes, created}. rows: ordered step dicts
    {sid,title,code,who,result,owner}. save_state(state) persists the state note (after every Atera write). Returns a JSON-able result;
    an Atera problem is returned as action=error, never raised, so one bad onboarding cannot stop the others or auto-queue."""
    iid, name, cid = inst['iid'], inst['name'], inst['cid']
    brand = inst.get('brand') or DEFAULT_BRAND; tcid = BRANDS[brand][0]
    res = {'instance': iid, 'name': name, 'company': brand, 'ticket_customer': tcid, 'client_customer': cid}
    for n, r in enumerate(rows, 1): r['n'], r['total'] = n, len(rows)
    st = parse_state(inst.get('notes')); tech = tech_id()
    persist = (lambda s: None) if at.dry_run else save_state
    try:
        if st is not None:
            return _sync_existing(at, res, st, rows, tech, persist)
        title = ticket_title(name)
        existing = find_existing(at, tcid, title, inst.get('created'))
        if existing:
            st = {'id': existing['TicketID'], 'number': existing.get('TicketNumber') or '', 'cust': tcid,
                  'resolved': existing.get('TicketStatus') in ('Resolved', 'Closed'), 'steps': {r['sid']: r['code'] for r in rows}}
            persist(st); res['adopted_existing_ticket'] = st['id']
            return _sync_existing(at, res, st, rows, tech, persist)
        contact, why = find_requester(at, brand)
        if not contact:
            res.update(action='waiting_internal_contact', reason=why)
            return res
        payload = build_create_payload(iid, name, cid, rows, contact['EndUserID'], tech, brand)
        opening = build_comment_payload(f'Ticket opened by Grok Bot for the {name} onboarding. Step updates are posted here as internal notes.', tech)
        res['requester'] = {'EndUserID': contact['EndUserID'], 'email': contact.get('Email'), 'name': ' '.join(x for x in (contact.get('Firstname'), contact.get('Lastname')) if x)}
        if at.dry_run:
            at.sent.append({'method': 'POST', 'path': '/tickets', 'body': payload})
            res.update(action='would_create_ticket', create_payload=payload, opening_comment_payload=opening, opening_comment_path='/tickets/<new id>/comments')
            return res
        resp = at.post('/tickets', payload, note=f'create onboarding ticket for {iid}')
        tid = int((resp or {}).get('ActionID') or 0); found = None
        if tid:
            try: found = at.get(f'/tickets/{tid}')
            except RuntimeError: found = None
        if not found or (found.get('TicketTitle') or '') != title or found.get('CustomerID') != tcid:
            found = find_existing(at, tcid, title, inst.get('created'))
        if not found:
            res.update(action='error', reason='ticket was created but could not be confirmed; the next pass adopts it by title'); return res
        st = {'id': found['TicketID'], 'number': found.get('TicketNumber') or '', 'cust': tcid, 'resolved': False, 'steps': {r['sid']: r['code'] for r in rows}}
        persist(st)
        at.post(f'/tickets/{st["id"]}/comments', opening, note='opening note')
        res.update(action='created_ticket', ticket_id=st['id'], ticket_number=st['number'])
        return res
    except RuntimeError as e:
        res.update(action='error', reason=str(e)[:300]); return res


def _sync_existing(at, res, st, rows, tech, persist):
    changes = diff_steps(st['steps'], rows); payloads = []
    for ch in changes:
        p = build_comment_payload(ch['text'], tech)
        at.post(f'/tickets/{st["id"]}/comments', p, note=f'step {ch["sid"]} {ch["old"]}->{ch["new"]}')
        payloads.append({'path': f'/tickets/{st["id"]}/comments', 'body': p})
        st['steps'][ch['sid']] = ch['new']; persist(st)
    if not at.dry_run:   # the silent changes (in progress, new todo rows, removed rows): next pass starts from what is true now
        st['steps'] = {r['sid']: r['code'] for r in rows}
    done = all_complete(rows)
    if done and not st['resolved']:
        s = build_comment_payload(build_final_summary(res['name'], rows), tech)
        at.post(f'/tickets/{st["id"]}/comments', s, note='final summary'); payloads.append({'path': f'/tickets/{st["id"]}/comments', 'body': s})
        v = {'TicketStatus': 'Resolved'}
        at.post(f'/tickets/{st["id"]}', v, note='resolve'); payloads.append({'path': f'/tickets/{st["id"]}', 'body': v})
        st['resolved'] = True
    elif st['resolved'] and not done:
        v = {'TicketStatus': 'Open'}
        at.post(f'/tickets/{st["id"]}', v, note='reopen'); payloads.append({'path': f'/tickets/{st["id"]}', 'body': v})
        st['resolved'] = False
    persist(st)
    res.update(action='synced' if payloads else 'no_change', ticket_id=st['id'], comments=len(changes), resolved=st['resolved'])
    if at.dry_run and payloads: res['payloads'] = payloads
    return res


# ---------- resolve-on-remove (gated by ONB_RESOLVE_TICKET_ON_REMOVE, default off) ----------
# A local map keeps instance id -> ticket id after the SharePoint notes are deleted. The watcher posts the
# internal note and resolves the ticket only when the setting is on; the map is updated either way.
TICKET_MAP_DEFAULT = '/workspace/onboarding/state/ticket-map.json'
USER_TZ = ZoneInfo('America/New_York')


def ticket_map_path():
    return pathlib.Path(os.environ.get('ONB_TICKET_MAP') or TICKET_MAP_DEFAULT)


def resolve_on_remove_enabled():
    """Default OFF. Only 'on' / '1' / 'yes' / 'true' (any case) turns it on."""
    return (os.environ.get('ONB_RESOLVE_TICKET_ON_REMOVE') or 'off').strip().lower() in ('on', '1', 'yes', 'true')


def load_ticket_map():
    """{instance_id: {ticket_id, name, brand, ...}}. Missing or unreadable file -> empty map. Never raises."""
    p = ticket_map_path()
    try:
        raw = json.loads(p.read_text())
        inst = raw.get('instances', raw) if isinstance(raw, dict) else {}
        return {str(k): dict(v) for k, v in inst.items() if isinstance(v, dict)}
    except (OSError, ValueError, TypeError):
        return {}


def save_ticket_map(mp):
    """Atomic replace of the map file. Never raises (a failed write is retried next pass)."""
    p = ticket_map_path()
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
        tmp = p.with_suffix('.json.tmp')
        tmp.write_text(json.dumps({'instances': mp}, indent=2, default=str) + '\n')
        tmp.replace(p)
    except OSError:
        pass


def upsert_ticket_map(mp, iid, ticket_id, name=None, brand=None, **extra):
    """Insert or update one entry. ticket_id is required to keep the entry. Returns the map."""
    if not iid or not ticket_id:
        return mp
    rec = mp.get(str(iid), {})
    rec['ticket_id'] = int(ticket_id)
    if name: rec['name'] = name
    if brand: rec['brand'] = brand
    rec.update({k: v for k, v in extra.items() if v is not None})
    mp[str(iid)] = rec
    return mp


def map_entry_from_instance(i):
    """Build a map entry from a live SharePoint instance (notes hold the ticket id), or None."""
    st = parse_state((i or {}).get('Notes') or '')
    if not st: return None
    return {'ticket_id': int(st['id']), 'name': ((i.get('Title') or '').strip() or None),
            'brand': brand_of(i.get('Notes')), 'ticket_number': st.get('number') or ''}


def backfill_ticket_map(mp, insts):
    """Add or refresh entries from current instances that already have a ticket in their notes. Does not drop absent ones."""
    for i in insts or []:
        if (i.get('OnbInstanceId') or '').startswith('_'): continue
        ent = map_entry_from_instance(i)
        if not ent: continue
        rec = mp.get(i['OnbInstanceId'], {})
        rec.update({k: v for k, v in ent.items() if v})
        rec['absent'] = 0
        rec['archived'] = bool(i.get('Archived'))
        mp[i['OnbInstanceId']] = rec
    return mp


def removal_comment(who, when=None):
    """Exact wording Allen asked for. Date is in America/New_York. who defaults to 'a team member'."""
    who = re.sub(r'[\r\n]+', ' ', str(who or '')).strip() or 'a team member'
    if when is None:
        when = datetime.datetime.now(USER_TZ)
    elif isinstance(when, str):
        try:
            when = datetime.datetime.fromisoformat(when.replace('Z', '+00:00')).astimezone(USER_TZ)
        except ValueError:
            when = datetime.datetime.now(USER_TZ)
    elif getattr(when, 'tzinfo', None) is None:
        when = when.replace(tzinfo=datetime.timezone.utc).astimezone(USER_TZ)
    else:
        when = when.astimezone(USER_TZ)
    date = when.strftime('%B %d, %Y').replace(' 0', ' ')
    return f'Removed from the onboarding tool by {who} on {date}. Ticket resolved.'


def resolve_ticket_on_remove(at, ticket_id, who='a team member', when=None, name=''):
    """Post the internal removal note and set TicketStatus Resolved. Uses the same TechnicianId and IsInternal=true as other comments.
    Returns {ok, ticket_id, comment, payloads}. On Atera error, action=error (does not raise). dry_run posts nothing."""
    tid = int(ticket_id)
    text = removal_comment(who, when)
    tech = tech_id()
    comment = build_comment_payload(text, tech)
    status = {'TicketStatus': 'Resolved'}
    res = {'ok': True, 'action': 'resolved_on_remove', 'ticket_id': tid, 'comment': text, 'name': name, 'who': who}
    payloads = [{'path': f'/tickets/{tid}/comments', 'body': comment}, {'path': f'/tickets/{tid}', 'body': status}]
    try:
        at.post(f'/tickets/{tid}/comments', comment, note='removed from the onboarding tool')
        at.post(f'/tickets/{tid}', status, note='resolve on remove')
        if at.dry_run: res['payloads'] = payloads; res['action'] = 'would_resolve_on_remove'
        res['payloads'] = payloads if at.dry_run else res.get('payloads', payloads)
        return res
    except (RuntimeError, Exception) as e:
        res.update(ok=False, action='error', reason=str(e)[:300], payloads=payloads)
        return res
