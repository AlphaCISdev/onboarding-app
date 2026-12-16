"""namematch - name normalisation, similarity scoring and the "does this client already exist?" decision logic.

Pure Python (no network, no SharePoint, no secrets). Used by botctl.py, atera_write.py and the tests.
The browser has a line-for-line twin in namematch.js (same normalisation and scoring; tools/test_namematch.py checks both
against the same vectors). Scores are whole numbers 0-100.

Normalisation (customer names): lower-case, strip accents, '&' -> 'and', drop periods and apostrophes ("M.E.M." -> "mem",
"Tom's" -> "toms"), other punctuation -> space, then drop filler words (inc, llc, ltd, corp, co, company, pc, pllc, the, and ...)
unless that would leave nothing. The compact form is the remaining words joined with no spaces.

Scoring (best of): identical compact form = 100 ("same name"); same word set in another order = 95; edit-distance ratio on the
compact forms; word overlap (Dice); one name's words all inside the other's (>= 3 letters) = 75; same first word (>= 5 letters) = 70.
Customers: similar at >= 70. Contacts: similar name at >= 80 (same e-mail = 100).
"Strong" = the same normalised name, or the same domain (or, for contacts, the same e-mail). Strong matches never get a silent create.
"""
import re, unicodedata

SIMILAR_MIN = 70          # customers / clients
CONTACT_MIN = 80          # contacts (by name)
MAX_SHOWN = 5
FILLER = {'inc', 'incorporated', 'llc', 'ltd', 'limited', 'llp', 'lp', 'corp', 'corporation', 'co', 'company', 'pc', 'pllc', 'pa', 'plc', 'the', 'and'}
TITLES = {'dr', 'mr', 'mrs', 'ms', 'miss', 'prof', 'jr', 'sr', 'ii', 'iii'}
FREE_MAIL = {'gmail.com', 'yahoo.com', 'outlook.com', 'hotmail.com', 'aol.com', 'icloud.com', 'live.com', 'msn.com', 'me.com', 'comcast.net', 'att.net', 'bellsouth.net'}


def _clean(s):
    s = unicodedata.normalize('NFKD', str(s or ''))
    s = ''.join(c for c in s if not unicodedata.combining(c)).lower()
    s = s.replace('&', ' and ')
    s = re.sub(r"[.'\u2019`]", '', s)
    return re.sub(r'[^a-z0-9]+', ' ', s).split()


def tokens(name, kind='customer'):
    t = _clean(name)
    if kind == 'contact':
        k = [w for w in t if w not in TITLES]
        return k or t
    k = [w for w in t if w not in FILLER]
    return k or t


def norm(name, kind='customer'):
    """Normalised, space-separated key (what two names must share to be 'the same name')."""
    return ' '.join(tokens(name, kind))


def compact(name, kind='customer'):
    return ''.join(tokens(name, kind))


def lev(a, b):
    if a == b: return 0
    if not a: return len(b)
    if not b: return len(a)
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def _r(x): return int(x + 0.5)


def score(a, b, kind='customer'):
    """(0-100, reason) for two names."""
    ta, tb = tokens(a, kind), tokens(b, kind)
    ca, cb = ''.join(ta), ''.join(tb)
    if not ca or not cb: return 0, ''
    if ca == cb: return 100, 'same name'
    sa, sb = set(ta), set(tb)
    best, why = _r(100 * (1 - lev(ca, cb) / max(len(ca), len(cb)))), 'similar spelling'
    inter = len(sa & sb)
    dice = _r(100 * 2 * inter / (len(sa) + len(sb)))
    if sa == sb: dice = 95                       # same words in another order: close, but not the identical name
    if dice > best: best, why = dice, ('same words, different order' if sa == sb else 'shared words')
    small, big = (sa, sb) if len(sa) <= len(sb) else (sb, sa)
    if inter == len(small) and len(big) > len(small) and len(''.join(small)) >= 3 and best < 75: best, why = 75, 'one name contains the other'
    if ta[0] == tb[0] and len(ta[0]) >= 5 and best < 70: best, why = 70, 'same first word'
    return best, why


def clean_domain(d):
    d = str(d or '').strip().lower()
    d = re.sub(r'^https?://', '', d); d = re.sub(r'^www\.', '', d)
    return d.split('/')[0].strip()


def email_domain(e):
    m = re.search(r'@([^@\s>]+)\s*>?\s*$', str(e or '').strip().lower())
    return m.group(1) if m else ''


def rank_customers(name, domain, customers, cemail=''):
    """customers: [{'id','name','domain'}]. -> matches best first: {'id','name','domain','score','why','strong'}."""
    d = clean_domain(domain); ed = email_domain(cemail)
    out = []
    for c in customers:
        cn, cd = c.get('name') or '', clean_domain(c.get('domain'))
        sc, why = score(name, cn)
        strong = sc == 100
        if d and cd and d == cd: sc, why, strong = 100, ('same name and domain' if strong else 'same domain'), True
        elif not strong and ed and cd and ed == cd and ed not in FREE_MAIL and sc < 85: sc, why = 85, 'contact e-mail domain matches this client'
        if sc >= SIMILAR_MIN: out.append({'id': c.get('id'), 'name': cn, 'domain': cd, 'score': sc, 'why': why, 'strong': strong})
    out.sort(key=lambda m: (-m['score'], str(m['name']).lower()))
    return out[:MAX_SHOWN]


def rank_contacts(name, email, contacts, customer_id=None):
    """contacts: [{'id','cust','name','email'}]. With customer_id, other customers' contacts only count on the same e-mail."""
    em = str(email or '').strip().lower(); out = []
    for c in contacts:
        ce = str(c.get('email') or '').strip().lower(); same_cust = customer_id is not None and str(c.get('cust')) == str(customer_id)
        if em and ce == em: sc, why, strong = 100, 'same e-mail', True
        else:
            if customer_id is not None and not same_cust: continue
            sc, why = score(name, c.get('name') or '', 'contact'); strong = False
            if sc < CONTACT_MIN: continue
        out.append({'id': c.get('id'), 'cust': c.get('cust'), 'name': c.get('name') or '', 'email': ce, 'score': sc, 'why': why, 'strong': strong, 'same_customer': same_cust})
    out.sort(key=lambda m: (-m['score'], not m['same_customer'], str(m['name']).lower()))
    return out[:MAX_SHOWN]


# ---------- the choice the user made on the + New client form (stored on the request) ----------
def parse_choice(text, kind):
    """kind 'Customer' or 'Contact'. Latest 'Customer choice: existing #123' / 'Customer choice: new' line wins -> ('existing', '123') | ('new', None) | None."""
    last = None
    for m in re.finditer(r'(?m)(?:^|(?<=\] ))' + kind + r' choice:\s*(?:existing\s*#?(\d+)|(new))\b', text or '', re.I):
        last = ('existing', m.group(1)) if m.group(1) else ('new', None)
    return last


# ---------- decisions (pure) ----------
def decide_customer(choice, matches):
    """The request-time decision. choice: parse_choice() result. matches: rank_customers() against LIVE Atera.
    -> {'action': 'link'|'create'|'ask', ...}.  Never 'create' next to a strong match; never silently 'create' next to a similar one."""
    if choice and choice[0] == 'existing': return {'action': 'link', 'id': str(choice[1]), 'why': 'chosen in the form'}
    strong = [m for m in matches if m['strong']]
    if strong:
        return {'action': 'ask', 'allow_new': False, 'candidates': matches,
                'why': 'Atera already has a client with this exact name or domain' + (' (you chose "new", but nothing is created next to an exact match)' if choice else '')}
    if matches:
        if choice and choice[0] == 'new': return {'action': 'create', 'why': 'similar clients exist, but you chose to create a new one'}
        return {'action': 'ask', 'allow_new': True, 'candidates': matches, 'why': 'similar clients exist and no choice was made'}
    return {'action': 'create', 'why': 'no similar client in Atera'}


def decide_contact(choice, email, same_customer_matches, linked_customer):
    """After the customer is known. same_customer_matches: rank_contacts(..., customer_id) (or [] for a brand-new customer).
    -> {'action': 'skip'|'create'|'ask', ...}"""
    em = str(email or '').strip().lower()
    for m in same_customer_matches:
        if m['strong'] and m['same_customer']: return {'action': 'skip', 'id': m['id'], 'why': 'this e-mail is already a contact on the client'}
    if choice and choice[0] == 'existing': return {'action': 'skip', 'id': choice[1], 'why': 'chosen in the form'}
    sim = [m for m in same_customer_matches if m['same_customer']]
    if sim and not choice: return {'action': 'ask', 'candidates': sim, 'why': 'a contact with a similar name already exists on this client'}
    return {'action': 'create', 'why': 'no matching contact' if not sim else 'you chose to create a new contact'}


def decide_record(system, linked_id, records, name, domain=''):
    """For the step runner (Atera nc-1.3, QuickBooks nc-2.1, Cynet nc-3.1). records: [{'id','name','domain'?}] from that system.
    -> {'decision': 'link'|'ambiguous'|'create', 'id', 'name', 'why', 'candidates'}.
    link  = record exists (linked id still there, or exactly one exact normalised-name / same-domain match): link it, mark the step done.
    ambiguous = only similar (or several exact) records: ask a person.   create = nothing similar: the step may create."""
    if linked_id:
        for r in records:
            if str(r.get('id')) == str(linked_id): return {'decision': 'link', 'id': str(r['id']), 'name': r.get('name'), 'why': 'linked id', 'candidates': []}
    m = rank_customers(name, domain, records)
    strong = [x for x in m if x['strong']]
    if len(strong) == 1: return {'decision': 'link', 'id': str(strong[0]['id']), 'name': strong[0]['name'], 'why': strong[0]['why'], 'candidates': []}
    if strong: return {'decision': 'ambiguous', 'id': None, 'name': None, 'why': 'several exact matches', 'candidates': m}
    if m: return {'decision': 'ambiguous', 'id': None, 'name': None, 'why': 'only similar names', 'candidates': m}
    return {'decision': 'create', 'id': None, 'name': None, 'why': 'no similar record', 'candidates': []}
