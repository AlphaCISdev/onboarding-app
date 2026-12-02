/* Alpha CIS Onboarding - static SPA for GitHub Pages (v2 UI: customers list, phase cards, Team/Grokbot tags).
 * Sign-in: Microsoft 365 via MSAL (auth code + PKCE). Shared state: SharePoint lists via Microsoft Graph (delegated).
 * No localStorage for app state (MSAL keeps its own token cache). ?mock=1 = in-memory store for testing, no SharePoint.
 * Contains no secrets. */
'use strict';
const CFG = window.ONB_CONFIG || {};
const GRAPH = 'https://graph.microsoft.com/v1.0';
const MOCK = new URLSearchParams(location.search).get('mock') === '1';
const STATUSES = ['todo', 'in_progress', 'needs_input', 'done', 'skipped'];
const QSTATES = ['queued', 'running', 'completed', 'failed'];
const TAGS = ['BOT', 'BOT+CLIENT', 'CLIENT', 'MANUAL'];
const BOT_TAGS = ['BOT', 'BOT+CLIENT'];
const AUTO_TXT = {api: 'Grokbot via the Atera API key: reads freely, writes need no approval for @alphacis.com / guest requesters (duplicates always stop the write)', browser: 'Grokbot in the signed-in box browser (Atera, Cynet)',
  signin: 'Grokbot in a vendor portal; needs a signed-in session on the box (one-time MFA by a person)', human: 'a person does this; Grokbot never queues it',
  now: 'Grokbot on the box (research, files)', token: 'Grokbot via the Atera API key (falls back to the browser)'};

const $ = s => document.querySelector(s);
const $$ = s => Array.from(document.querySelectorAll(s));
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]));
const nowIso = () => new Date().toISOString();
const fmt = t => t ? new Date(t).toLocaleString([], {month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit'}) : '';
const slug = s => (String(s).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 50) || 'onboarding');
const rid = () => Math.random().toString(36).slice(2, 7);
class ConflictError extends Error {}

// ---------- SharePoint list schema (column internal names) ----------
const TEXT = {text: {}}, MULTI = {text: {allowMultipleLines: true, textType: 'plain', linesForEditing: 6}}, NUM = {number: {}}, BOOL = {boolean: {}};
const SCHEMA = {
  instances: [['OnbInstanceId', TEXT, true, ['OnbKey']], ['Track', TEXT], ['AteraCustomerId', TEXT], ['Notes', MULTI], ['Archived', BOOL],
    ['CreatedByName', TEXT], ['CreatedAtIso', TEXT], ['UpdatedByName', TEXT], ['UpdatedAtIso', TEXT]],
  steps: [['OnbInstanceId', TEXT, true, ['OnbKey']], ['StepId', TEXT], ['Sort', NUM], ['Section', TEXT], ['StepGroup', TEXT], ['Tag', TEXT], ['Auto', TEXT],
    ['ApprovalRequired', BOOL], ['Approved', BOOL], ['ApprovedBy', TEXT], ['Status', TEXT], ['StatusBy', TEXT], ['StatusAtIso', TEXT],
    ['BotQueue', TEXT], ['BotResult', MULTI], ['Notes', MULTI], ['IsCustom', BOOL], ['Detail', MULTI], ['UpdatedByName', TEXT], ['UpdatedAtIso', TEXT]],
  events: [['OnbInstanceId', TEXT, true, ['OnbKey']], ['StepId', TEXT], ['Who', TEXT], ['TsIso', TEXT]]
};
// app object <-> SharePoint fields
const MAP = {
  instances: {name: 'Title', id: 'OnbInstanceId', track: 'Track', atera: 'AteraCustomerId', notes: 'Notes', archived: 'Archived',
    createdBy: 'CreatedByName', createdAt: 'CreatedAtIso', updatedBy: 'UpdatedByName', updatedAt: 'UpdatedAtIso'},
  steps: {title: 'Title', instanceId: 'OnbInstanceId', id: 'StepId', sort: 'Sort', section: 'Section', group: 'StepGroup', tag: 'Tag', auto: 'Auto',
    approvalRequired: 'ApprovalRequired', approved: 'Approved', approvedBy: 'ApprovedBy', status: 'Status', statusBy: 'StatusBy', statusAt: 'StatusAtIso',
    botQueue: 'BotQueue', botResult: 'BotResult', notes: 'Notes', custom: 'IsCustom', detail: 'Detail', updatedBy: 'UpdatedByName', updatedAt: 'UpdatedAtIso'},
  events: {what: 'Title', instanceId: 'OnbInstanceId', stepId: 'StepId', who: 'Who', ts: 'TsIso'}
};
;
// Runtime map: schema column name -> the column's REAL internal name on SharePoint (Graph columnDefinition.name).
// SharePoint may store a column under a different internal name/casing than the one we asked for, and listItem
// fields are keyed (case-sensitively) by that internal name, so every read/write/filter goes through fld().
const COLS = {instances: {}, steps: {}, events: {}};
const fld = (kind, n) => (COLS[kind] && COLS[kind][n]) || n;
// Find the column for schema name n: exact internal name, then case-insensitive internal name, then display name.
function matchCol(cols, n) {
  const lc = String(n).toLowerCase(), w = cols.filter(c => !c.readOnly);
  return cols.find(c => c.name === n && !c.readOnly) || w.find(c => String(c.name || '').toLowerCase() === lc)
    || w.find(c => !c.hidden && String(c.displayName || '').toLowerCase() === lc) || w.find(c => String(c.displayName || '').toLowerCase() === lc) || null;
}
function matchAny(cols, names) { for (const n of names) { const c = matchCol(cols, n); if (c) return c; } return null; }
const colDesc = c => `${c.name} / "${c.displayName}"` + (c.hidden ? ' [hidden]' : '') + (c.readOnly ? ' [readOnly]' : '') + (c.indexed ? ' [indexed]' : '');
function toFields(kind, obj) {
  const m = MAP[kind], f = {};
  for (const [k, v] of Object.entries(obj)) {
    if (!(k in m)) continue;
    f[fld(kind, m[k])] = k === 'detail' ? (v ? JSON.stringify(v) : '') : (v === undefined ? null : v);
  }
  return f;
}
function fromItem(kind, item) {
  const m = MAP[kind], f = item.fields || {}, o = {itemId: item.id, etag: item.eTag || f['@odata.etag']};
  for (const [k, col] of Object.entries(m)) o[k] = f[fld(kind, col)] ?? null;
  if (kind === 'steps') {
    try { o.detail = o.detail ? JSON.parse(o.detail) : null; } catch { o.detail = null; }
    o.status = STATUSES.includes(o.status) ? o.status : 'todo';
    o.sort = Number(o.sort || 0); o.approved = !!o.approved; o.approvalRequired = !!o.approvalRequired; o.custom = !!o.custom;
  }
  if (kind === 'instances') o.archived = !!o.archived;
  return o;
}

// ---------- Graph store ----------
class GraphStore {
  constructor(auth) { this.auth = auth; this.siteId = null; this.listIds = {}; this.missingCols = []; }
  async req(method, path, body, extra = {}) {
    const token = await this.auth.token(extra.scopes || CFG.scopes);
    const headers = {Authorization: 'Bearer ' + token, Accept: 'application/json', Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly'};
    if (body) headers['Content-Type'] = 'application/json';
    if (extra.etag) headers['If-Match'] = extra.etag;
    const r = await fetch(path.startsWith('http') ? path : GRAPH + path, {method, headers, body: body ? JSON.stringify(body) : undefined, cache: 'no-store'});
    if (r.status === 412) throw new ConflictError('Changed by someone else');
    if (r.status === 204) return null;
    const j = await r.json().catch(() => ({}));
    if (!r.ok) { const e = new Error((j.error && j.error.message) || ('HTTP ' + r.status)); e.status = r.status; throw e; }
    return j;
  }
  async all(path) {
    let out = [], next = path;
    while (next) { const j = await this.req('GET', next); out = out.concat(j.value || []); next = j['@odata.nextLink']; }
    return out;
  }
  async site() {
    if (!this.siteId) this.siteId = (await this.req('GET', (!CFG.sitePath || CFG.sitePath === '/') ? `/sites/${CFG.siteHostname}?$select=id,displayName,webUrl` : `/sites/${CFG.siteHostname}:${CFG.sitePath}?$select=id,displayName,webUrl`)).id;
    return this.siteId;
  }
  async resolveLists() {
    const sid = await this.site();
    const lists = await this.all(`/sites/${sid}/lists?$select=id,displayName,name`);
    this.listIds = {};
    for (const k of Object.keys(CFG.lists)) {
      const l = lists.find(x => x.displayName === CFG.lists[k] || x.name === CFG.lists[k]);
      if (l) this.listIds[k] = l.id;
    }
    const missing = Object.keys(CFG.lists).filter(k => !this.listIds[k]);
    if (!missing.length) await this.resolveColumns();
    return missing;   // missing lists; unresolved columns are in this.missingCols
  }
  async columns(listId) {   // include hidden/readOnly so nothing is invisible to us
    return this.all(`/sites/${this.siteId}/lists/${listId}/columns?$select=id,name,displayName,hidden,readOnly,indexed`);
  }
  async resolveColumns() {
    this.missingCols = [];
    for (const k of Object.keys(SCHEMA)) {
      if (!this.listIds[k]) continue;
      const cols = await this.columns(this.listIds[k]);
      COLS[k] = {};
      for (const [n, , , alts] of SCHEMA[k]) {
        const c = matchAny(cols, [n].concat(alts || []));
        if (c) COLS[k][n] = c.name; else this.missingCols.push(`${CFG.lists[k]}.${n}`);
      }
    }
    return this.missingCols;
  }
  lp(kind) { return `/sites/${this.siteId}/lists/${this.listIds[kind]}`; }
  async items(kind, filter) {
    const q = '?$expand=fields&$top=999' + (filter ? '&$filter=' + encodeURIComponent(filter) : '');
    return (await this.all(this.lp(kind) + '/items' + q)).map(i => fromItem(kind, i));
  }
  async load(curInstanceId) {
    const [instances, steps] = await Promise.all([this.items('instances'), this.items('steps')]);
    const events = curInstanceId ? await this.items('events', `fields/${fld('events', 'OnbInstanceId')} eq '${curInstanceId.replace(/'/g, "''")}'`) : [];
    return {instances, steps, events};
  }
  async create(kind, obj) {
    const j = await this.req('POST', this.lp(kind) + '/items', {fields: toFields(kind, obj)});
    return fromItem(kind, j);
  }
  async createMany(kind, objs) {   // $batch, 20 per request
    for (let i = 0; i < objs.length; i += 20) {
      const chunk = objs.slice(i, i + 20);
      const body = {requests: chunk.map((o, n) => ({id: String(n + 1), method: 'POST', url: this.lp(kind) + '/items',
        headers: {'Content-Type': 'application/json'}, body: {fields: toFields(kind, o)}}))};
      const j = await this.req('POST', '/$batch', body);
      const bad = (j.responses || []).filter(r => r.status >= 300);
      if (bad.length) throw new Error(`${bad.length} item(s) failed: ` + ((bad[0].body && bad[0].body.error && bad[0].body.error.message) || bad[0].status));
    }
  }
  async update(kind, obj, patch) {
    const j = await this.req('PATCH', this.lp(kind) + `/items/${obj.itemId}/fields`, toFields(kind, patch), {etag: obj.etag});
    return j;
  }
  async ensureLists(log) {
    const sid = await this.site();
    const adm = CFG.adminScopes.concat(CFG.scopes);
    const lists = await this.all(`/sites/${sid}/lists?$select=id,displayName,name`);
    const problems = [];
    for (const k of Object.keys(SCHEMA)) {
      const name = CFG.lists[k];
      let l = lists.find(x => x.displayName === name || x.name === name);
      if (!l) {
        log(`Creating list ${name}…`);
        l = await this.req('POST', `/sites/${sid}/lists`, {displayName: name, list: {template: 'genericList'}}, {scopes: adm});
        log(`  created list ${name}`);
      }
      let cols = await this.columns(l.id);
      const want = new Set(SCHEMA[k].flatMap(([n, , , alts]) => [n].concat(alts || [])).map(x => x.toLowerCase()));
      const shown = cols.filter(c => !c.hidden || want.has(String(c.name).toLowerCase()) || want.has(String(c.displayName).toLowerCase()));
      log(`${name}: columns on SharePoint (internal name / display name):\n    ` + shown.map(colDesc).join('\n    '));
      let added = 0;
      for (const [n, def, idx, alts] of SCHEMA[k]) {
        const names = [n].concat(alts || []);
        let c = matchAny(cols, names);
        if (c) {
          if (c.name !== n) log(`  ${n} -> using existing column ${colDesc(c)}`);
        } else {
          for (const cand of names) {
            let r = null;
            try {   // create WITHOUT indexed; indexing is a separate, optional PATCH below
              r = await this.req('POST', `/sites/${sid}/lists/${l.id}/columns`, Object.assign({name: cand, displayName: cand}, def), {scopes: adm});
              added++;
              log(`  added column ${cand} -> SharePoint returned ` + (r ? colDesc(r) : '(no body)'));
            } catch (e) { log(`  could not add column ${cand}: ${e.message}`); continue; }
            cols = await this.columns(l.id);
            c = matchCol(cols, cand) || (r && r.id ? cols.find(x => x.id === r.id && !x.readOnly) : null) || null;
            if (c) { if (c.name !== n) log(`  ${n} -> mapped to ${colDesc(c)}`); break; }
            log(`  ${cand} was created but is not visible as a writable column; trying another name`);
          }
        }
        if (!c) { problems.push(`${name}.${n}`); continue; }
        if (idx && !c.indexed && c.id) {
          try { await this.req('PATCH', `/sites/${sid}/lists/${l.id}/columns/${c.id}`, {indexed: true}, {scopes: adm}); log(`  indexed ${c.name}`); }
          catch (e) { log(`  (optional) could not index ${c.name}: ${e.message}`); }
        }
      }
      log(`List ${name} OK` + (added ? ` (${added} column(s) added)` : ' (already complete)'));
    }
    await this.resolveLists();
    for (const k of Object.keys(COLS)) {
      const diff = Object.entries(COLS[k]).filter(([a, b]) => a !== b);
      if (diff.length) log(`${CFG.lists[k]} column mapping: ` + diff.map(([a, b]) => `${a} -> ${b}`).join(', '));
    }
    const bad = problems.concat(this.missingCols.filter(x => !problems.includes(x)));
    if (bad.length) throw new Error('These columns could not be created or found: ' + bad.join(', '));
  }
}

// ---------- in-memory mock store (?mock=1) ----------
class MockStore {
  constructor() { this.db = {instances: [], steps: [], events: []}; this.n = 1; }
  async resolveLists() { return []; }
  async ensureLists(log) { log('Mock mode: nothing to create.'); }
  clone(x) { return JSON.parse(JSON.stringify(x)); }
  async load(cur) {
    return {instances: this.clone(this.db.instances), steps: this.clone(this.db.steps),
      events: this.clone(this.db.events.filter(e => e.instanceId === cur))};
  }
  async create(kind, obj) { const o = Object.assign({}, obj, {itemId: String(this.n++), etag: '"1"'}); this.db[kind].push(o); return this.clone(o); }
  async createMany(kind, objs) { for (const o of objs) await this.create(kind, o); }
  async update(kind, obj, patch) {
    const o = this.db[kind].find(x => x.itemId === obj.itemId);
    if (!o) throw new Error('not found');
    if (obj.etag && o.etag !== obj.etag) throw new ConflictError('Changed by someone else');
    Object.assign(o, patch); o.etag = '"' + (parseInt(o.etag.slice(1)) + 1) + '"';
  }
}

// ---------- auth ----------
const Auth = {
  app: null, account: null,
  async init() {
    this.app = new msal.PublicClientApplication({
      auth: {clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/' + CFG.tenantId, redirectUri: CFG.redirectUri || location.origin + location.pathname},
      cache: {cacheLocation: 'localStorage'}   // MSAL token cache only; app state is never stored locally
    });
    await this.app.initialize();
    const r = await this.app.handleRedirectPromise();
    this.account = (r && r.account) || this.app.getAllAccounts()[0] || null;
    if (this.account) this.app.setActiveAccount(this.account);
    return this.account;
  },
  login() { return this.app.loginRedirect({scopes: CFG.scopes}); },
  logout() { return this.app.logoutRedirect({account: this.account}); },
  async token(scopes) {
    try { return (await this.app.acquireTokenSilent({scopes, account: this.account})).accessToken; }
    catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) { await this.app.acquireTokenRedirect({scopes, account: this.account}); }
      throw e;
    }
  },
  name() { return this.account ? (this.account.name || this.account.username) : 'unknown'; }
};

// ---------- app state ----------
const S = {store: null, catalog: null, who: 'unknown', instances: [], steps: [], events: [], cur: null, tog: new Map(), showArch: false, legacy: null, timer: null, busy: false};

function configured() {
  const bad = v => !v || /YOUR_/.test(v);
  return !(bad(CFG.tenantId) || bad(CFG.clientId) || bad(CFG.siteHostname) || bad(CFG.sitePath));
}
function screen(html) { $('#app').classList.add('hide'); const s = $('#screen'); s.classList.remove('hide'); s.innerHTML = html; }
function showApp() { $('#screen').classList.add('hide'); $('#app').classList.remove('hide'); }
function banner(t, err) { const b = $('#banner'); if (!t) { b.classList.add('hide'); return; } b.textContent = t; b.className = err ? 'err' : ''; }
function setSync(t) { $('#sync').textContent = t; }


const NOTE_HEAD = /\[(\d{4}-\d{2}-\d{2}T[^\]]*?Z) ([^\]]+)\] ?/g;
function parseNotes(raw) {
  const s = String(raw || '');
  if (!s.trim()) return [];
  const ms = [...s.matchAll(NOTE_HEAD)];
  if (!ms.length) return [{who: '', ts: '', text: s.replace(/\s+$/, '')}];
  const out = [];
  if (ms[0].index > 0) {
    const lead = s.slice(0, ms[0].index).trim();
    if (lead) out.push({who: '', ts: '', text: lead});
  }
  ms.forEach((m, i) => {
    const start = m.index + m[0].length;
    const end = i + 1 < ms.length ? ms[i + 1].index : s.length;
    let text = s.slice(start, end).replace(/\s+$/, '');
    // App-appended notes use millisecond timestamps and may be multi-line. Older bot/textarea
    // notes used second-precision stamps; a blank line after those is treated as a separate
    // unattributed note so text typed into the old shared box is not shown under that author.
    if (!/\.\d{3}Z$/.test(m[1])) {
      const parts = text.split(/\n\n+/);
      text = parts.shift();
      out.push({ts: m[1], who: m[2].trim(), text});
      const rest = parts.join('\n\n').trim();
      if (rest) out.push({who: '', ts: '', text: rest});
      return;
    }
    out.push({ts: m[1], who: m[2].trim(), text});
  });
  return out;
}
function notesHtml(notes, attrs) {
  const entries = parseNotes(notes);
  const list = entries.length
    ? `<div class="notelist">${entries.map(e => `<div class="noteitem"><div class="notewho">${e.who ? esc(e.who) : 'Unknown author'}</div><div class="meta">${e.ts ? esc(fmt(e.ts) || e.ts) : ''}</div><div class="notetext">${esc(e.text)}</div></div>`).join('')}</div>`
    : '<p class="note">No notes yet.</p>';
  return `${list}<div class="addnote"><textarea ${attrs} placeholder="Write a note, then click Add note. Your signed-in name is saved on it." rows="2"></textarea><button type="button" class="small">Add note</button></div>`;
}
function appendNote(existing, text) {
  const t = String(text || '').trim();
  if (!t) return null;
  const line = `[${nowIso()} ${S.who}] ${t}`;
  const cur = String(existing || '').replace(/\s+$/, '');
  return cur ? cur + '\n\n' + line : line;
}
async function addNoteFrom(el) {
  const box = el.closest('.addnote');
  const ta = box && box.querySelector('textarea');
  if (!ta) return;
  const existing = ta.dataset.inst ? (curInst() || {}).notes : (findStep(ta.dataset.key) || {}).notes;
  const next = appendNote(existing, ta.value);
  if (!next) return;
  delete ta.dataset.dirty;
  ta.value = '';
  if (ta.dataset.inst) await patchInst({notes: next}, 'notes updated');
  else await patchStep(ta.dataset.key, {notes: next}, 'notes updated');
}

// ---------- catalog lookups (new catalog first, then the frozen legacy catalog for onboardings made from the old 39 steps) ----------
const FIN = st => st === 'done' || st === 'skipped';
const TAG_LABEL = {BOT: 'Grokbot', 'BOT+CLIENT': 'Grokbot', CLIENT: 'Client', MANUAL: 'Team'};
const TAG_CLS = {BOT: 'owner-bot', 'BOT+CLIENT': 'owner-bot', CLIENT: 'owner-client', MANUAL: 'owner-team'};
const TAG_OPT = {BOT: 'Grokbot', 'BOT+CLIENT': 'Grokbot + client', CLIENT: 'Client', MANUAL: 'Team'};
const STATUS_LABEL = {todo: 'To do', in_progress: 'In progress', needs_input: 'Needs input', done: 'Done', skipped: 'N/A'};
const STATE_PILL = {done: ['ok', 'Done'], na: ['', 'N/A'], failed: ['bad', 'Failed'], needs: ['warn', 'Needs input'], working: ['info', 'In progress'],
  queued: ['queued', 'Queued for Grokbot'], blocked: ['', 'Waiting'], ready: ['warn', 'Ready']};
const STATUS_PILL = {'Complete': 'ok', 'Needs attention': 'bad', 'In progress': 'info', 'Not started': ''};

// Atera link state of a customer. A request made in this tool stores a marker in AteraCustomerId until the runner
// (botctl process-customer-requests) creates the customer in Atera and writes the real id back. No secret ever lives in this client.
const AT_PENDING = 'pending_atera', AT_REVIEW = 'needs_review', AT_ERROR = 'atera_error';
function ateraState(i) {
  const a = String((i && i.atera) || '').trim();
  if (!a) return null;
  if (a === AT_PENDING) return {k: 'pending', cls: 'warn', text: 'Pending Atera'};
  if (a === AT_REVIEW) return {k: 'review', cls: 'bad', text: 'Duplicate (needs review)'};
  if (a === AT_ERROR) return {k: 'error', cls: 'bad', text: 'Atera error (see notes)'};
  return {k: 'ready', cls: 'ok', text: /^\d+$/.test(a) ? `Ready (Atera #${a})` : `Atera ${a}`};
}
const ateraBadge = i => { const s = ateraState(i); return s ? `<span class="pill ${s.cls}" data-atera="${s.k}">${esc(s.text)}</span>` : ''; };
const normName = s => String(s || '').toLowerCase().replace(/[^a-z0-9 ]+/g, ' ').replace(/\b(inc|llc|ltd|llp|corp|corporation|co|company|pc|pllc|the)\b/g, ' ').split(/\s+/).filter(Boolean).join(' ');
function catStep(track, id) { const t = S.catalog.tracks[track]; return t ? t.steps.find(s => s.id === id) : null; }
function legStep(track, id) { const t = S.legacy && S.legacy.tracks && S.legacy.tracks[track]; return t ? t.steps.find(s => s.id === id) : null; }
function defOf(inst, s) { return s.custom ? null : (catStep(inst.track, s.id) || legStep(inst.track, s.id)); }

// Approval policy (NB-7): a requester on @alphacis.com or a guest in the tenant needs no approval. Anyone else keeps the old tick.
// Steps marked `hold` in the catalog (purchases, recurring invoicing, report recipients, contact creation) always keep the tick.
// the bot scripts re-check the same policy from the requester's e-mail; this client check only decides what the page shows.
const POLICY_DOMAINS = (CFG.policyDomains || ['alphacis.com']).map(x => String(x).toLowerCase());
function requesterPolicy(email, acct) {
  const e = String(email || '').toLowerCase(), dom = e.split('@').pop();
  if (e.includes('#ext#')) return {ok: true, why: 'guest account'};
  if (e && POLICY_DOMAINS.includes(dom)) return {ok: true, why: '@' + dom};
  const claims = (acct && acct.idTokenClaims) || {}, home = acct && String(acct.homeAccountId || '').split('.').pop();
  if (acct && (claims.acct === 1 || (home && acct.tenantId && home.toLowerCase() !== String(acct.tenantId).toLowerCase()))) return {ok: true, why: 'guest account'};
  return {ok: false, why: ''};
}
const policyNow = () => requesterPolicy(S.email, MOCK ? null : Auth.account);
function stepView(inst, s) {   // merge shared state with the static guide content
  const d = defOf(inst, s);
  const c = (s.custom ? s.detail : d) || s.detail || {};
  const v = Object.assign({guide: [], method: [], inputs: [], done: '', human: '', template_note: '', depends: [], merged_from: [], email: null}, c, s);
  if (d && (d.lock_tag || d.manual_only)) v.tag = d.tag;            // email steps are always Team, whatever an old row says
  v.manualOnly = !!(d && d.manual_only);
  v.manual = v.manualOnly || !BOT_TAGS.includes(v.tag);
  v.bot = !v.manual;
  v.withClient = !!(d && d.with_client) || v.tag === 'BOT+CLIENT';
  v.gated = v.bot && !!(s.approvalRequired || (d && d.approval));      // the catalog adds gates the old rows never had
  v.hold = v.gated && !!(d && (d.hold || (d.merged_into && (catStep(inst.track, d.merged_into) || {}).hold)));
  const pol = policyNow();
  v.autoOk = v.gated && !v.hold && pol.ok;                              // no approval needed for this requester
  v.autoWhy = pol.why;
  v.gate = v.gated && !v.autoOk;                                        // the tick is only shown / required when the policy does not cover it
  v.gateLabel = v.hold ? ((d && d.gate_label) || 'Held: not covered by auto-approval. Tick here before Grokbot does this.')
    : 'Your account is not on @alphacis.com and is not a guest, so this change needs an approval tick before Grokbot makes it.';
  v.def = d;
  return v;
}
function depDone(inst, dep, rows) {
  const r = rows.get(dep);
  if (r) return FIN(r.status);
  const d = catStep(inst.track, dep);               // a merged step that an old onboarding does not have: use the old steps it replaced
  if (d && d.merged_from && d.merged_from.length) return d.merged_from.map(x => rows.get(x)).filter(Boolean).every(x => FIN(x.status));
  return true;
}
function stateOf(inst, v, rows) {
  const waiting = (v.depends || []).filter(dep => !depDone(inst, dep, rows));
  let state;
  if (v.status === 'done') state = 'done';
  else if (v.status === 'skipped') state = 'na';
  else if (v.botQueue === 'failed') state = 'failed';
  else if (v.status === 'needs_input') state = 'needs';
  else if (v.status === 'in_progress' || v.botQueue === 'running') state = 'working';
  else if (v.botQueue === 'queued') state = 'queued';
  else if (waiting.length) state = 'blocked';
  else state = 'ready';
  return {state, waiting};
}
const instSteps = id => S.steps.filter(s => s.instanceId === id).sort((a, b) => a.sort - b.sort || String(a.id).localeCompare(String(b.id)));
const curInst = () => S.instances.find(i => i.id === S.cur);
function buildSteps(I) {
  const rows = instSteps(I.id), map = new Map(rows.map(s => [s.id, s]));
  const out = rows.map(s => { const v = stepView(I, s); return Object.assign(v, stateOf(I, v, map)); });
  const next = out.find(v => ['failed', 'needs', 'working', 'ready'].includes(v.state));
  out.forEach(v => { v.defOpen = ['failed', 'needs', 'working'].includes(v.state) || (next && next.id === v.id); });
  return out;
}
function progress(steps) {
  const c = {}; STATUSES.forEach(x => c[x] = 0); const q = {}; QSTATES.forEach(x => q[x] = 0);
  steps.forEach(s => { c[s.status] = (c[s.status] || 0) + 1; if (s.botQueue) q[s.botQueue] = (q[s.botQueue] || 0) + 1; });
  const total = steps.length, applicable = total - c.skipped, done = c.done;
  return {total, applicable, done, na: c.skipped, percent: applicable ? Math.round(100 * done / applicable) : 0, c, q};
}
function custStatus(P, steps) {
  if (P.applicable && P.done === P.applicable) return 'Complete';
  if (steps.some(s => s.state === 'failed' || s.state === 'needs')) return 'Needs attention';
  if (P.done > 0 || steps.some(s => s.state === 'working' || s.state === 'queued')) return 'In progress';
  return 'Not started';
}
const nextStep = steps => steps.find(s => ['failed', 'needs', 'working', 'queued', 'ready'].includes(s.state));
const bar = (p, big) => `<div class="bar ${big ? 'big' : ''} ${p === 100 ? 'complete' : ''}" role="progressbar" aria-valuenow="${p}" aria-valuemin="0" aria-valuemax="100"><i style="width:${p}%"></i></div>`;
const ownerPills = v => `<span class="pill ${TAG_CLS[v.tag] || 'owner-team'}">${TAG_LABEL[v.tag] || 'Team'}</span>${v.withClient && v.tag !== 'CLIENT' ? ' <span class="pill owner-client">+ client</span>' : ''}`;
const queueable = steps => steps.filter(s => s.bot && ['ready', 'failed'].includes(s.state));

// ---------- data refresh ----------
function routeId() { const h = decodeURIComponent(location.hash.slice(1)); return (h && h !== '/') ? h : null; }
async function refresh(force) {
  if (S.busy && !force) return;
  try {
    S.cur = routeId();
    const d = await S.store.load(S.cur);
    S.instances = d.instances; S.steps = d.steps; S.events = d.events;
    if (S.cur && !S.instances.some(i => i.id === S.cur)) S.cur = null;
    render();
    setSync((MOCK ? 'in-memory · ' : 'synced ') + new Date().toLocaleTimeString([], {hour: 'numeric', minute: '2-digit', second: '2-digit'}));
  } catch (e) {
    console.error(e); setSync('offline – retrying');
    if (e.status === 403) banner('SharePoint said "access denied". Ask an admin to grant you access to the onboarding site.', true);
  }
}
function render() {
  const a = document.activeElement;
  if (a && a.tagName === 'TEXTAREA' && a.dataset.dirty) return;   // don't clobber typing
  if (S.cur) renderCustomer(); else renderHome();
}

// ---------- customers list ----------
function renderHome() {
  const L = S.instances.filter(i => S.showArch || !i.archived).sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)));
  const info = L.map(i => { const st = buildSteps(i), P = progress(st); return {i, st, P, status: custStatus(P, st), next: nextStep(st)}; });
  const counts = info.reduce((m, x) => ((m[x.status] = (m[x.status] || 0) + 1), m), {});
  const queued = info.reduce((n, x) => n + x.st.filter(s => s.state === 'queued').length, 0);
  $('#view').innerHTML = `<div class="row spread"><div><h1>Customers</h1>
    <div class="muted small">${info.length} onboarding${info.length === 1 ? '' : 's'} · ${queued} step${queued === 1 ? '' : 's'} queued for Grokbot${Object.entries(counts).map(([k, v]) => ` · ${v} ${k.toLowerCase()}`).join('')} · <a href="#/" data-archtoggle>${S.showArch ? 'hide archived' : 'show archived'}</a></div></div>
    <div class="row"><button class="primary" id="newcustbtn">+ New customer</button><button id="newbtn">Add existing customer</button></div></div>
    <div class="card" style="margin-top:16px;padding:6px 10px">${info.length ? `<table><thead><tr><th>Customer</th><th>Status</th><th style="width:30%">Progress</th><th class="hide-sm">Next step</th></tr></thead><tbody>${info.map(({i, st, P, status, next}) => {
      const T = S.catalog.tracks[i.track];
      return `<tr class="click" data-open="${esc(i.id)}"><td><strong>${esc(i.name)}</strong>${i.archived ? ' <span class="meta">(archived)</span>' : ''}<div class="muted small">${esc(T ? T.title : i.track)}</div><div style="margin-top:2px">${ateraBadge(i)}</div></td>
        <td><span class="pill ${STATUS_PILL[status] || ''}">${status}</span></td>
        <td><div class="row">${bar(P.percent)}<span class="small muted">${P.percent}%</span></div></td>
        <td class="hide-sm small">${next ? `${ownerPills(next)} ${esc(next.title)}` : (st.length ? '-' : '<span class="muted">Onboarding not started</span>')}</td></tr>`;
    }).join('')}</tbody></table>` : '<div class="empty muted">No customers yet. Click “New customer” to start.</div>'}</div>
    <p class="note legend">Owner tags: <span class="pill owner-team">Team</span> a person does it (all client emails are sent by hand) · <span class="pill owner-bot">Grokbot</span> the bot does it, (held steps wait for the approval tick) · <span class="pill owner-client">+ client</span> the client has to act too.</p>`;
  wire();
}

// ---------- Atera request panel ----------
function ateraPanel(I, steps) {
  const a = ateraState(I); let h = '';
  if (a && a.k === 'pending') h += `<div class="card"><h2>Atera customer: pending</h2><p class="note">Grokbot creates this customer in Atera automatically within about 30 minutes (each runner cycle). It checks for an existing customer with the same name or domain first, and creates nothing if it finds one. No address, ZIP or phone is ever entered. This page updates by itself.</p></div>`;
  if (a && a.k === 'review') h += `<div class="card"><h2>Duplicate: needs review</h2><p class="note">An Atera customer with the same name or domain already exists, so nothing was created or changed. The matching customers are listed in the notes below. If one of them is this customer, link it; otherwise archive this request.</p>
    <form id="linkf" class="flex"><input name="aid" inputmode="numeric" pattern="[0-9]+" placeholder="Existing Atera customer ID" required style="width:240px"><button class="primary">Use this Atera customer</button><button type="button" data-arch="1">Cancel request (archive)</button></form></div>`;
  if (a && a.k === 'error') h += `<div class="card"><h2>Atera error</h2><p class="note">Grokbot could not finish creating the Atera customer (see the notes for the reason). Nothing was deleted.</p><button data-retry="1">Try again</button></div>`;
  if (!steps.length && I.track === 'new-client') h += `<div class="card"><h2>Start onboarding?</h2><p class="note">No onboarding steps yet. Starting adds the 24-step New Client onboarding to this customer. Nothing is queued for Grokbot and no email is sent: Team sends the first three emails by hand.</p><button class="primary" data-start="1">Start the 24-step onboarding</button></div>`;
  return h;
}

// ---------- customer page ----------
function renderCustomer() {
  const I = curInst();
  if (!I) { $('#view').innerHTML = '<div class="card">Customer not found. <a href="#/">Back to all customers</a></div>'; return; }
  const steps = buildSteps(I), P = progress(steps), T = S.catalog.tracks[I.track], status = custStatus(P, steps), nq = queueable(steps).length;
  const secs = []; steps.forEach(s => { let x = secs.find(z => z.name === s.section); if (!x) secs.push(x = {name: s.section, steps: []}); x.steps.push(s); });
  const chips = STATUSES.filter(x => P.c[x]).map(x => `<span class="pill ${x === 'done' ? 'ok' : x === 'needs_input' ? 'warn' : x === 'in_progress' ? 'info' : ''}">${STATUS_LABEL[x]}: ${P.c[x]}</span>`).join('')
    + QSTATES.filter(x => P.q[x] && x !== 'completed').map(x => `<span class="pill ${x === 'failed' ? 'bad' : 'queued'}">Grokbot ${x}: ${P.q[x]}</span>`).join('');
  let h = `<div class="card"><div class="row spread"><div><a href="#/" class="small">← All customers</a><h1>${esc(I.name)}</h1>
    <div class="muted small">${esc(T ? T.title : I.track)} · created by ${esc(I.createdBy || '')} ${fmt(I.createdAt)} · last change ${esc(I.updatedBy || '')} ${fmt(I.updatedAt)}</div></div>
    <div class="row">${ateraBadge(I)}<span class="pill ${STATUS_PILL[status] || ''}">${status}</span>
    <button class="bot" data-q="all" ${nq ? '' : 'disabled'}>Queue all ready Grokbot steps (${nq})</button>
    <button data-arch="1">${I.archived ? 'Unarchive' : 'Archive'}</button></div></div>
    <div class="row" style="margin-top:14px">${bar(P.percent, true)}<strong>${P.percent}%</strong><span class="muted small">${P.done} of ${P.applicable} steps${P.na ? ` (${P.na} N/A)` : ''}</span></div>
    <div class="chips">${chips}</div>
    ${T && T.desc ? `<p class="note" style="margin-bottom:0">${esc(T.desc)}</p>` : ''}
    <details style="margin-top:8px"><summary class="note">Onboarding notes</summary>${notesHtml(I.notes || '', 'data-inst="notes"')}</details></div>`;
  h += ateraPanel(I, steps);
  for (const sec of secs) {
    const sp = progress(sec.steps), q = queueable(sec.steps).length, note = T && T.section_notes && T.section_notes[sec.name];
    h += `<div class="card sec"><div class="row spread"><h2 style="margin:0">${esc(sec.name)} <span class="muted small">${sp.done}/${sp.applicable}</span></h2>
      ${sec.steps.some(s => s.bot) ? `<button class="bot small" data-q="sec" data-sec="${esc(sec.name)}" ${q ? '' : 'disabled'}>Queue section for Grokbot (${q})</button>` : ''}</div>
      <div style="margin-top:8px">${bar(sp.percent)}</div>${note ? `<p class="note phase-note">${esc(note)}</p>` : ''}`;
    let g = null;
    for (const s of sec.steps) { if (s.group !== g) { g = s.group; if (g) h += `<div class="grp">${esc(g)}</div>`; } h += stepHtml(I, s); }
    h += '</div>';
  }
  h += `<div class="card"><b>Add a step</b> <span class="note">(custom steps work in any onboarding)</span>
    <form id="addf" class="flex" style="margin-top:6px">
    <input name="title" placeholder="Step title / instruction" required maxlength="250" style="flex:2;min-width:220px">
    <input name="section" placeholder="Section" value="Custom" maxlength="120" style="width:140px">
    <select name="tag">${TAGS.map(t => `<option value="${t}">${TAG_OPT[t]}</option>`).join('')}</select>
    <textarea name="guide" placeholder="Click-by-click guide, one step per line (optional)" style="flex-basis:100%"></textarea>
    <button class="primary">Add step</button></form></div>
    <div class="card"><h2>Activity</h2><div id="log" class="log">${S.events.slice().sort((a, b) => String(b.ts).localeCompare(String(a.ts))).slice(0, 40)
      .map(e => `<div><b>${esc(e.who)}</b> ${esc(e.stepId || '')} ${esc(e.what)}<br><span class="meta">${fmt(e.ts)}</span></div>`).join('') || '<p class="note">No activity yet.</p>'}</div></div>`;
  $('#view').innerHTML = h; wire();
}
function emailParts(I, v) {
  const rep = t => String(t || '').replace(/\[(CLIENT|EMPLOYEE) NAME\]/g, I.name);
  return {subject: rep(v.email.subject), body: rep(v.email.body), note: v.email.note || ''};
}
function stepHtml(I, v) {
  const k = v.id, [pc, pt] = STATE_PILL[v.state], closed = v.state === 'done' || v.state === 'na';
  const open = S.tog.has(k) ? S.tog.get(k) : !!v.defOpen;
  const L = (t, a) => a && a.length ? `<h4>${t}</h4><ol>${a.map(x => `<li>${esc(x)}</li>`).join('')}</ol>` : '';
  let email = '';
  if (v.email) {
    const e = emailParts(I, v);
    email = `<h4>Draft text (you send it; the app and Grokbot never send)</h4><div class="emailbox">
      ${e.note ? `<div class="small warn-line">${esc(e.note)}</div>` : ''}
      <div class="small"><b>Subject:</b> ${esc(e.subject)}</div>
      <textarea readonly rows="14">${esc(e.body)}</textarea>
      <div class="actions"><button data-copy="${esc(k)}">Copy text</button><button class="primary" data-mail="${esc(k)}">Open in mail app</button></div></div>`;
  }
  const gate = v.gate ? (closed
    ? (v.approved ? `<div class="meta" style="margin-top:4px">Approved by ${esc(v.approvedBy || '')}</div>` : '')
    : `<div class="gate"><label><input type="checkbox" data-appr="${esc(k)}" ${v.approved ? 'checked' : ''}><span><b>${v.hold ? 'Held.' : 'Approval needed.'}</b> ${esc(v.gateLabel)}</span></label>
      <div class="small ${v.approved ? 'gate-ok' : 'muted'}">${v.approved ? `Ticked by ${esc(v.approvedBy || '')}. Grokbot can do this now.` : 'Grokbot prepares the change and stops (needs input) until this is ticked.'}</div></div>`)
    : (v.autoOk && !closed ? `<div class="meta auto-ok" style="margin-top:4px">No approval needed (${esc(v.autoWhy)} requester). Duplicate checks still stop the change.</div>` : '');
  const staleQ = v.manual && v.botQueue === 'queued' ? `<div class="small warn-line" style="color:var(--warn)">An old queue request is still on this step. Grokbot skips it (this one is manual). Click Unqueue.</div>` : '';
  return `<div class="step ${v.manual ? 'manual' : 'bot'} ${v.state === 'blocked' ? 'blocked' : ''}" data-step="${esc(k)}">
    <div class="step-head">
      ${v.manual ? `<input type="checkbox" data-chk="${esc(k)}" ${v.status === 'done' ? 'checked' : ''} title="Mark done">` : ''}
      ${ownerPills(v)}
      <span class="step-title ${v.status === 'done' ? 'done' : v.status === 'skipped' ? 'skipped' : ''}" data-tog="${esc(k)}">${esc(v.title)} <span class="meta">${esc(k)}</span></span>
      <span class="pill ${pc}">${pt}</span>
      ${v.bot ? `<button class="bot small" data-q="one" data-step="${esc(k)}" ${['ready', 'failed', 'needs'].includes(v.state) ? '' : 'disabled'}>Queue for Grokbot</button>` : ''}
      ${v.botQueue === 'queued' ? `<button class="small" data-unq="${esc(k)}">Unqueue</button>` : ''}</div>
    ${v.state === 'blocked' ? `<div class="meta waiting">Waiting on: ${v.waiting.map(w => esc((catStep(I.track, w) || legStep(I.track, w) || {title: w}).title)).join(', ')}</div>` : ''}
    ${staleQ}${gate}
    <div class="meta" style="margin-top:4px">${v.updatedBy ? `Last change: ${esc(v.updatedBy)} · ${fmt(v.updatedAt)}` : 'No changes yet'}${v.statusBy ? ` · status by ${esc(v.statusBy)} ${fmt(v.statusAt)}` : ''}</div>
    <details class="sd" data-k="${esc(k)}" data-def="${v.defOpen ? 1 : 0}" ${open ? 'open' : ''}><summary>Instructions and update</summary><div class="det">
      ${L(v.manual ? 'What to do' : 'Click-by-click guide (if a person has to do it)', v.guide)}
      ${email}
      ${v.bot ? L('What Grokbot does' + (v.auto && AUTO_TXT[v.auto] ? ` (${AUTO_TXT[v.auto]})` : ''), v.method) : ''}
      ${v.inputs && v.inputs.length ? `<h4>Inputs</h4><div>${v.inputs.map(esc).join(' · ')}</div>` : ''}
      ${v.done ? `<h4>Done when</h4><div>${esc(v.done)}</div>` : ''}
      ${v.human ? `<h4>${v.manual ? 'Who does what' : 'Human / client input'}</h4><div>${esc(v.human)}</div>` : ''}
      ${v.merged_from && v.merged_from.length ? `<div class="meta" style="margin-top:8px">Replaces the old steps ${v.merged_from.map(esc).join(', ')}.</div>` : ''}
      ${v.template_note ? `<details><summary class="note">Original template note</summary><pre class="res">${esc(v.template_note)}</pre></details>` : ''}
      <h4>Status</h4><select class="stsel" data-stat="${esc(k)}">${STATUSES.map(x => `<option value="${x}" ${x === v.status ? 'selected' : ''}>${STATUS_LABEL[x]}</option>`).join('')}</select>
      ${v.bot || v.botResult ? `<h4>Grokbot result</h4><pre class="res">${esc(v.botResult || '—')}</pre>` : ''}
      <h4>Notes</h4>${notesHtml(v.notes || '', `data-key="${esc(k)}"`)}
    </div></details></div>`;
}

// ---------- mutations ----------
async function act(fn) {
  S.busy = true;
  try { await fn(); banner(''); }
  catch (e) {
    console.error(e);
    if (e instanceof ConflictError) banner('Someone else changed this at the same time. The latest version has been loaded; please check and redo your change.', true);
    else banner('Save failed: ' + e.message, true);
  } finally { S.busy = false; await refresh(true); }
}
function findStep(k) { return S.steps.find(s => s.instanceId === S.cur && s.id === k); }
async function logEvent(instanceId, stepId, what) {
  try { await S.store.create('events', {what: String(what).slice(0, 250), instanceId, stepId: stepId || '', who: S.who, ts: nowIso()}); } catch (e) { console.warn('event log failed', e); }
}
async function patchStep(k, patch, what) {
  const s = findStep(k); if (!s) throw new Error('step not found');
  await S.store.update('steps', s, Object.assign({}, patch, {updatedBy: S.who, updatedAt: nowIso()}));
  await logEvent(S.cur, k, what);
}
const setStatus = (k, st) => act(async () => {
  const I = curInst(), s = findStep(k), v = s && stepView(I, s);
  if (v && st === 'done' && v.gate && !s.approved) throw new Error(v.hold ? 'This step is held: tick the approval first before marking it done.' : 'Your account is not on @alphacis.com or a guest, so tick the approval first before marking this done.');
  await patchStep(k, {status: st, statusBy: S.who, statusAt: nowIso()}, 'status → ' + st);
});
async function queueSteps(list) {
  const I = curInst();
  for (const s of list) {
    const row = findStep(s.id); if (!row) continue;
    if (stepView(I, row).manual) continue;           // manual steps (all client emails) can never be queued for Grokbot
    const v = stepView(I, row), p = policyNow();
    // the requester's e-mail is kept in ApprovedBy of the step (it is NOT an approval): botctl re-checks the policy from it
    await patchStep(s.id, Object.assign({botQueue: 'queued'}, v.gated && S.email && !row.approved ? {approvedBy: S.email} : {}), 'queued for Grokbot' + (v.autoOk ? ` (no approval needed: ${p.why} requester)` : ''));
  }
}
async function patchInst(patch, what) {
  const I = curInst();
  await S.store.update('instances', I, Object.assign({}, patch, {updatedBy: S.who, updatedAt: nowIso()}));
  await logEvent(I.id, '', what);
}
async function copyText(t) {
  try { await navigator.clipboard.writeText(t); }
  catch { const ta = document.createElement('textarea'); ta.value = t; document.body.append(ta); ta.select(); try { document.execCommand('copy'); } catch {} ta.remove(); }
}
function wire() {
  const I = curInst();
  $$('[data-open]').forEach(e => e.onclick = () => { S.tog.clear(); location.hash = e.dataset.open; });
  $$('[data-archtoggle]').forEach(e => e.onclick = ev => { ev.preventDefault(); S.showArch = !S.showArch; render(); });
  const nb = $('#newbtn'); if (nb) nb.onclick = () => $('#addDialog').showModal();
  const nc = $('#newcustbtn'); if (nc) nc.onclick = () => { $('#custErr').textContent = ''; $('#custDialog').showModal(); };
  if (!I) return;
  $$('[data-tog]').forEach(e => e.onclick = () => { const d = e.closest('.step').querySelector('details.sd'); d.open = !d.open; });
  $$('details.sd').forEach(d => d.ontoggle = () => { const def = d.dataset.def === '1'; if (d.open === def) S.tog.delete(d.dataset.k); else S.tog.set(d.dataset.k, d.open); });
  $$('[data-chk]').forEach(e => e.onchange = () => setStatus(e.dataset.chk, e.checked ? 'done' : 'todo'));
  $$('[data-stat]').forEach(e => e.onchange = () => setStatus(e.dataset.stat, e.value));
  $$('[data-appr]').forEach(e => e.onchange = () => act(() => patchStep(e.dataset.appr, {approved: e.checked, approvedBy: e.checked ? S.who : ''}, e.checked ? 'approval ticked' : 'approval removed')));
  $$('[data-unq]').forEach(e => e.onclick = () => act(() => patchStep(e.dataset.unq, {botQueue: ''}, 'removed from Grokbot queue')));
  $$('[data-q]').forEach(e => e.onclick = () => act(async () => {
    let list = queueable(buildSteps(I));
    if (e.dataset.q === 'one') list = buildSteps(I).filter(s => s.id === e.dataset.step && s.bot && ['ready', 'failed', 'needs'].includes(s.state));
    if (e.dataset.q === 'sec') list = list.filter(s => s.section === e.dataset.sec);
    await queueSteps(list); setSync(`Queued ${list.length} step(s) for Grokbot`);
  }));
  $$('[data-copy]').forEach(e => e.onclick = async () => {
    const v = buildSteps(I).find(s => s.id === e.dataset.copy); if (!v || !v.email) return;
    const p = emailParts(I, v); await copyText(`Subject: ${p.subject}\n\n${p.body}`); e.textContent = 'Copied'; setTimeout(() => { e.textContent = 'Copy text'; }, 1500);
  });
  $$('[data-mail]').forEach(e => e.onclick = async () => {
    const v = buildSteps(I).find(s => s.id === e.dataset.mail); if (!v || !v.email) return;
    const p = emailParts(I, v), url = `mailto:?subject=${encodeURIComponent(p.subject)}&body=${encodeURIComponent(p.body)}`;
    if (url.length < 1800) { location.href = url; return; }
    await copyText(p.body); location.href = `mailto:?subject=${encodeURIComponent(p.subject)}`;
    banner('The email is long, so the body was copied to your clipboard. Paste it into the new message. The app never sends email.');
  });
  $$('[data-arch]').forEach(e => e.onclick = () => act(() => patchInst({archived: !I.archived}, I.archived ? 'unarchived' : 'archived')));
  $$('[data-start]').forEach(e => e.onclick = () => act(async () => { await addSteps(I.id, I.track); await logEvent(I.id, '', 'started 24-step onboarding'); }));
  $$('[data-retry]').forEach(e => e.onclick = () => act(() => patchInst({atera: AT_PENDING}, 'Atera request retried')));
  const lf = $('#linkf');
  if (lf) lf.onsubmit = ev => { ev.preventDefault(); const aid = String(new FormData(lf).get('aid') || '').trim();
    if (!/^[0-9]+$/.test(aid)) return; act(() => patchInst({atera: aid, notes: appendNote(I.notes, `Linked to existing Atera customer #${aid} after the duplicate review.`)}, 'linked to Atera customer ' + aid)); };
  $$('.addnote textarea').forEach(e => {
    e.oninput = () => e.dataset.dirty = 1;
    e.onkeydown = ev => { if ((ev.ctrlKey || ev.metaKey) && ev.key === 'Enter') { ev.preventDefault(); act(() => addNoteFrom(e)); } };
  });
  $$('.addnote button').forEach(b => b.onclick = () => act(() => addNoteFrom(b)));
  const f = $('#addf');
  if (f) f.onsubmit = ev => { ev.preventDefault(); const d = Object.fromEntries(new FormData(f));
    act(async () => {
      const steps = instSteps(I.id), id = 'custom-' + rid();
      const guide = String(d.guide || '').split('\n').map(x => x.trim()).filter(Boolean);
      await S.store.create('steps', {title: d.title.trim(), instanceId: I.id, id, sort: (steps.length ? Math.max(...steps.map(s => s.sort)) : 0) + 1,
        section: (d.section || 'Custom').trim(), group: null, tag: d.tag, auto: BOT_TAGS.includes(d.tag) ? 'now' : 'human', approvalRequired: false, approved: false,
        status: 'todo', botQueue: '', botResult: '', notes: '', custom: true, detail: {guide, method: [], inputs: [], done: '', human: ''}, updatedBy: S.who, updatedAt: nowIso()});
      await logEvent(I.id, id, 'added custom step');
    }); };
}
async function addSteps(id, track) {
  const T = S.catalog.tracks[track]; if (!T) throw new Error('unknown track');
  await S.store.createMany('steps', T.steps.map((s, i) => ({title: s.title, instanceId: id, id: s.id, sort: s.sort ?? i, section: s.section, group: s.group || null,
    tag: s.tag, auto: s.auto, approvalRequired: !!s.approval, approved: false, status: 'todo', botQueue: '', botResult: '', notes: '',   // never queued
    custom: track === 'custom', detail: track === 'custom' ? {guide: s.guide, method: s.method, inputs: s.inputs, done: s.done, human: s.human} : null,
    updatedBy: '', updatedAt: ''})));
}
async function createInstance(name, track, atera, opts) {
  const T = S.catalog.tracks[track]; if (!T) throw new Error('unknown track');
  opts = opts || {};
  let base = slug(name), id = base + '-' + rid();
  const t = nowIso();
  await S.store.create('instances', {name, id, track, atera: atera || '', notes: opts.note ? appendNote('', opts.note) : '', archived: false, createdBy: S.who, createdAt: t, updatedBy: S.who, updatedAt: t});
  if (opts.withSteps !== false) await addSteps(id, track);
  await logEvent(id, '', `created instance (${track})`);
  return id;
}
// New customer: records the request (name, optional domain/contact, notes). The runner creates the Atera customer later; this client never talks to Atera.
const oneLine = s => String(s || '').replace(/[\[\]\r\n]+/g, ' ').replace(/\s+/g, ' ').trim();
async function createCustomerRequest(d) {
  const name = oneLine(d.name), domain = oneLine(d.domain).toLowerCase().replace(/^https?:\/\//, '').replace(/\/.*$/, '');
  const cname = oneLine(d.cname), cemail = oneLine(d.cemail).toLowerCase(), notes = oneLine(d.notes);
  if (!name) throw new Error('Enter the customer name.');
  if (domain && !/^[a-z0-9]([a-z0-9-]*[a-z0-9])?(\.[a-z0-9]([a-z0-9-]*[a-z0-9])?)+$/.test(domain)) throw new Error('The domain should look like example.com.');
  if (cemail && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(cemail)) throw new Error('The contact email does not look right.');
  if (S.instances.some(i => !i.archived && normName(i.name) === normName(name))) throw new Error('A customer with that name already exists in this tool. Open it from the list instead.');
  const note = ['New customer request (pending Atera)', `Customer: ${name}`, domain && `Domain: ${domain}`, (cname || cemail) && `Contact: ${[cname, cemail && '<' + cemail + '>'].filter(Boolean).join(' ')}`,
    `Requested by: ${S.email || S.who}`, notes && `Notes: ${notes}`].filter(Boolean).join('\n');
  return createInstance(name, 'new-client', AT_PENDING, {withSteps: d.start === 'on' || d.start === true, note});
}

// ---------- boot ----------
function notConfigured() {
  screen(`<h2>Not configured yet</h2>
    <p>This onboarding app needs a one-time setup before anyone can sign in. An admin must fill in <code>config.js</code> with:</p>
    <ul><li>Tenant ID ${/YOUR_/.test(CFG.tenantId || 'YOUR_') ? '— <b>missing</b>' : '✔'}</li>
    <li>SPA app (client) ID ${/YOUR_/.test(CFG.clientId || 'YOUR_') ? '— <b>missing</b>' : '✔'}</li>
    <li>SharePoint site hostname ${/YOUR_/.test(CFG.siteHostname || 'YOUR_') ? '— <b>missing</b>' : '✔'}</li>
    <li>SharePoint site path ${/YOUR_/.test(CFG.sitePath || 'YOUR_') ? '— <b>missing</b>' : '✔'}</li></ul>
    <p>Step-by-step instructions are in <code>docs/SETUP.md</code> in the repository.</p>
    <p class="note">Want to look around first? Open the <a href="?mock=1">test mode (?mock=1)</a>. It keeps everything in memory and saves nothing.</p>`);
  setSync('not configured');
}
async function startApp() {
  showApp();
  $('#trackSel').innerHTML = Object.entries(S.catalog.tracks).map(([k, v]) => `<option value="${k}">${esc(v.title)} (${v.steps.length} steps)</option>`).join('');
  $('#addCancel').onclick = () => $('#addDialog').close();
  $('#custCancel').onclick = () => $('#custDialog').close();
  $('#custf').onsubmit = ev => { ev.preventDefault(); const form = ev.target, d = Object.fromEntries(new FormData(form)); $('#custbtn').disabled = true; $('#custErr').textContent = '';
    S.busy = true;
    createCustomerRequest(d).then(async id => { S.tog.clear(); S.cur = id; location.hash = id; S.events = []; form.reset(); $('#custDialog').close(); banner(''); })
      .catch(e => { $('#custErr').textContent = e.message; })
      .finally(async () => { S.busy = false; $('#custbtn').disabled = false; await refresh(true); }); };
  $('#newf').onsubmit = ev => { ev.preventDefault(); const d = Object.fromEntries(new FormData(ev.target)); $('#createbtn').disabled = true;
    act(async () => { const id = await createInstance(d.name.trim(), d.track, (d.atera || '').trim()); S.tog.clear(); S.cur = id; location.hash = id; S.events = [];
      ev.target.reset(); $('#addDialog').close(); }).finally(() => $('#createbtn').disabled = false); };
  $('#adminbtn').classList.remove('hide');
  $('#adminbtn').onclick = () => $('#admin').classList.toggle('hide');
  await refresh(true);
  clearInterval(S.timer);
  S.timer = setInterval(refresh, Math.max(30, Math.min(60, CFG.refreshSeconds || 45)) * 1000);
}
function wireAdmin() {
  $('#createlists').onclick = async () => {
    const out = $('#adminlog'); out.classList.remove('hide'); out.textContent = '';
    const log = t => out.textContent += t + '\n';
    $('#createlists').disabled = true;
    try { await S.store.ensureLists(log); log('Done.'); if (!$('#screen').classList.contains('hide')) await startApp(); }
    catch (e) { log('Error: ' + e.message + (e.status === 403 ? '\nYou need to be a site owner, and Sites.Manage.All must be consented.' : '')); }
    finally { $('#createlists').disabled = false; }
  };
}
async function boot() {
  try { S.catalog = await (await fetch('catalog.json', {cache: 'no-store'})).json(); }
  catch (e) { screen('<h2>Could not load catalog.json</h2><p>' + esc(e.message) + '</p>'); return; }
  try { const r = await fetch('catalog-legacy.json', {cache: 'no-store'}); S.legacy = r.ok ? await r.json() : null; } catch { S.legacy = null; }   // old 39-step definitions, for existing onboardings
  wireAdmin();
  if (MOCK) {
    $('#mode').textContent = 'TEST MODE · in memory · nothing is saved'; $('#mode').classList.remove('hide');
    S.store = new MockStore(); S.who = 'Test User'; S.email = new URLSearchParams(location.search).get('as') || 'test.user@alphacis.com'; $('#user').textContent = S.who;
    return startApp();
  }
  if (!configured()) return notConfigured();
  if (!window.msal) { screen('<h2>Sign-in library failed to load</h2><p>Check your network or ad blocker and reload.</p>'); return; }
  try { await Auth.init(); }
  catch (e) { screen('<h2>Sign-in error</h2><p>' + esc(e.message) + '</p><p><a href="./">Try again</a></p>'); return; }
  if (!Auth.account) {
    screen(`<h2>Sign in</h2><p>Sign in with your Alpha CIS Microsoft 365 account to see and update onboarding progress.</p><button class="pri" id="signin">Sign in with Microsoft</button>`);
    $('#signin').onclick = () => Auth.login(); setSync('signed out'); return;
  }
  S.who = Auth.name(); S.email = (Auth.account && Auth.account.username) || ''; $('#user').textContent = S.who;
  $('#signout').classList.remove('hide'); $('#signout').onclick = () => Auth.logout();
  S.store = new GraphStore(Auth);
  try {
    const missing = await S.store.resolveLists();
    if (!missing.length && S.store.missingCols.length) {
      $('#adminbtn').classList.remove('hide'); $('#adminbtn').onclick = () => $('#admin').classList.toggle('hide');
      screen(`<h2>SharePoint columns missing</h2><p>Not found: <b>${S.store.missingCols.map(esc).join(', ')}</b>.</p>
        <p>A site owner should click <b>Admin → Create lists</b> (top right). It adds the missing columns.</p>`);
      $('#admin').classList.remove('hide'); return;
    }
    if (missing.length) {
      $('#adminbtn').classList.remove('hide'); $('#adminbtn').onclick = () => $('#admin').classList.toggle('hide');
      screen(`<h2>SharePoint lists not found</h2><p>Missing on the site: <b>${missing.map(k => esc(CFG.lists[k])).join(', ')}</b>.</p>
        <p>A site owner should click <b>Admin → Create lists</b> (top right) once. It creates the lists and columns automatically.</p>`);
      $('#admin').classList.remove('hide'); return;
    }
  } catch (e) {
    screen(`<h2>Can't reach the SharePoint site</h2><p>${esc(e.message)}</p><p class="note">Check <code>siteHostname</code> / <code>sitePath</code> in config.js and that you have access to the site.</p>`); return;
  }
  return startApp();
}
window.addEventListener('hashchange', () => { if (S.store) { S.events = []; refresh(true); } });
boot();
