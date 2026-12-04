// Name matching for the + New client form. Line-for-line twin of bot/namematch.py (same normalisation and scoring; both are tested
// against the same vectors). Pure functions: no network, no secrets. Scores are whole numbers 0-100.
(function (root) {
  const SIMILAR_MIN = 70, CONTACT_MIN = 80, MAX_SHOWN = 5;
  const FILLER = new Set(['inc', 'incorporated', 'llc', 'ltd', 'limited', 'llp', 'lp', 'corp', 'corporation', 'co', 'company', 'pc', 'pllc', 'pa', 'plc', 'the', 'and']);
  const TITLES = new Set(['dr', 'mr', 'mrs', 'ms', 'miss', 'prof', 'jr', 'sr', 'ii', 'iii']);
  const FREE_MAIL = new Set(['gmail.com', 'yahoo.com', 'outlook.com', 'hotmail.com', 'aol.com', 'icloud.com', 'live.com', 'msn.com', 'me.com', 'comcast.net', 'att.net', 'bellsouth.net']);
  const clean = s => String(s == null ? '' : s).normalize('NFKD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/&/g, ' and ')
    .replace(/[.'\u2019`]/g, '').replace(/[^a-z0-9]+/g, ' ').split(' ').filter(Boolean);
  function tokens(name, kind) {
    const t = clean(name);
    if (kind === 'contact') { const k = t.filter(w => !TITLES.has(w)); return k.length ? k : t; }
    const k = t.filter(w => !FILLER.has(w)); return k.length ? k : t;
  }
  const norm = (n, kind) => tokens(n, kind).join(' ');
  function lev(a, b) {
    if (a === b) return 0; if (!a) return b.length; if (!b) return a.length;
    let prev = Array.from({length: b.length + 1}, (_, i) => i);
    for (let i = 1; i <= a.length; i++) {
      const cur = [i];
      for (let j = 1; j <= b.length; j++) cur.push(Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] !== b[j - 1] ? 1 : 0)));
      prev = cur;
    }
    return prev[prev.length - 1];
  }
  const R = x => Math.floor(x + 0.5);
  function score(a, b, kind) {
    const ta = tokens(a, kind), tb = tokens(b, kind), ca = ta.join(''), cb = tb.join('');
    if (!ca || !cb) return [0, ''];
    if (ca === cb) return [100, 'same name'];
    const sa = new Set(ta), sb = new Set(tb);
    let best = R(100 * (1 - lev(ca, cb) / Math.max(ca.length, cb.length))), why = 'similar spelling';
    const inter = [...sa].filter(x => sb.has(x)).length, same = sa.size === sb.size && inter === sa.size;
    let dice = R(100 * 2 * inter / (sa.size + sb.size));
    if (same) dice = 95;
    if (dice > best) { best = dice; why = same ? 'same words, different order' : 'shared words'; }
    const [small, big] = sa.size <= sb.size ? [sa, sb] : [sb, sa];
    if (inter === small.size && big.size > small.size && [...small].join('').length >= 3 && best < 75) { best = 75; why = 'one name contains the other'; }
    if (ta[0] === tb[0] && ta[0].length >= 5 && best < 70) { best = 70; why = 'same first word'; }
    return [best, why];
  }
  function cleanDomain(d) { return String(d || '').trim().toLowerCase().replace(/^https?:\/\//, '').replace(/^www\./, '').split('/')[0].trim(); }
  function emailDomain(e) { const m = String(e || '').trim().toLowerCase().match(/@([^@\s>]+)\s*>?\s*$/); return m ? m[1] : ''; }
  function rankCustomers(name, domain, customers, cemail) {
    const d = cleanDomain(domain), ed = emailDomain(cemail), out = [];
    for (const c of customers) {
      const cn = c.name || '', cd = cleanDomain(c.domain);
      let [sc, why] = score(name, cn), strong = sc === 100;
      if (d && cd && d === cd) { why = strong ? 'same name and domain' : 'same domain'; sc = 100; strong = true; }
      else if (!strong && ed && cd && ed === cd && !FREE_MAIL.has(ed) && sc < 85) { sc = 85; why = 'contact e-mail domain matches this client'; }
      if (sc >= SIMILAR_MIN) out.push({id: c.id, name: cn, domain: cd, score: sc, why, strong});
    }
    out.sort((a, b) => b.score - a.score || String(a.name).toLowerCase().localeCompare(String(b.name).toLowerCase()));
    return out.slice(0, MAX_SHOWN);
  }
  function rankContacts(name, email, contacts, customerId) {
    const em = String(email || '').trim().toLowerCase(), out = [], has = customerId !== null && customerId !== undefined && customerId !== '';
    for (const c of contacts) {
      const ce = String(c.email || '').trim().toLowerCase(), same = has && String(c.cust) === String(customerId);
      let sc, why, strong;
      if (em && ce === em) { sc = 100; why = 'same e-mail'; strong = true; }
      else {
        if (has && !same) continue;
        [sc, why] = score(name, c.name || '', 'contact'); strong = false;
        if (sc < CONTACT_MIN) continue;
      }
      out.push({id: c.id, cust: c.cust, name: c.name || '', email: ce, score: sc, why, strong, same_customer: same});
    }
    out.sort((a, b) => b.score - a.score || (a.same_customer === b.same_customer ? 0 : a.same_customer ? -1 : 1) || String(a.name).toLowerCase().localeCompare(String(b.name).toLowerCase()));
    return out.slice(0, MAX_SHOWN);
  }
  root.NM = {tokens, norm, score, rankCustomers, rankContacts, cleanDomain, emailDomain, SIMILAR_MIN, CONTACT_MIN};
  if (typeof module !== 'undefined' && module.exports) module.exports = root.NM;
})(typeof window !== 'undefined' ? window : globalThis);
