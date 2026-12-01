/* Alpha CIS Onboarding - static SPA for GitHub Pages.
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
const AUTO_TXT = {now: 'bot can do it now (drafts, files, research)', browser: 'bot in the box browser (Atera, signed in)',
  token: 'bot via Atera API token (falls back to browser)', signin: 'bot after a one-time human sign-in on the box', human: 'needs a human; bot only prepares'};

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
const S = {store: null, catalog: null, who: 'unknown', instances: [], steps: [], events: [], cur: null, open: new Set(), timer: null, busy: false};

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

function catStep(track, id) { const t = S.catalog.tracks[track]; return t ? t.steps.find(s => s.id === id) : null; }
function stepView(inst, s) {   // merge shared state with the static guide content
  const c = (s.custom ? s.detail : catStep(inst.track, s.id)) || s.detail || {};
  return Object.assign({guide: [], method: [], inputs: [], done: '', human: '', template_note: ''}, c, s, {bot: BOT_TAGS.includes(s.tag)});
}
function progress(steps) {
  const c = {}; STATUSES.forEach(x => c[x] = 0); const q = {}; QSTATES.forEach(x => q[x] = 0);
  steps.forEach(s => { c[s.status] = (c[s.status] || 0) + 1; if (s.botQueue) q[s.botQueue] = (q[s.botQueue] || 0) + 1; });
  const total = steps.length, complete = c.done + c.skipped;
  return {total, complete, percent: total ? Math.round(100 * complete / total) : 0, c, q};
}
const instSteps = id => S.steps.filter(s => s.instanceId === id).sort((a, b) => a.sort - b.sort || String(a.id).localeCompare(String(b.id)));
const curInst = () => S.instances.find(i => i.id === S.cur);
const bar = (p, big) => `<div class="bar ${big ? 'big' : ''}"><i style="width:${p}%"></i></div>`;

async function refresh(force) {
  if (S.busy && !force) return;
  try {
    const d = await S.store.load(S.cur);
    S.instances = d.instances; S.steps = d.steps; S.events = d.events;
    if (!S.cur || !S.instances.some(i => i.id === S.cur)) {
      const h = decodeURIComponent(location.hash.slice(1));
      const vis = S.instances.filter(i => !i.archived);
      S.cur = S.instances.some(i => i.id === h) ? h : (vis[0] && vis[0].id) || null;
      if (S.cur && S.events.length === 0) S.events = (await S.store.load(S.cur)).events;
    }
    render();
    setSync((MOCK ? 'in-memory · ' : 'synced ') + new Date().toLocaleTimeString([], {hour: 'numeric', minute: '2-digit', second: '2-digit'}));
  } catch (e) {
    console.error(e); setSync('offline – retrying');
    if (e.status === 403) banner('SharePoint said "access denied". Ask an admin to grant you access to the onboarding site.', true);
  }
}

function render() { renderList(); renderInst(); renderLog(); }
function renderList() {
  const showArch = $('#showArchived').checked;
  const L = S.instances.filter(i => showArch || !i.archived).sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt)));
  $('#list').innerHTML = L.map(i => {
    const P = progress(instSteps(i.id)), t = S.catalog.tracks[i.track];
    return `<div class="inst ${i.id === S.cur ? 'sel' : ''}" data-id="${esc(i.id)}"><b>${esc(i.name)}${i.archived ? ' <span class="meta">(archived)</span>' : ''}</b>
      <small>${esc(t ? t.title : i.track)} · ${P.complete}/${P.total} · ${P.percent}%</small>${bar(P.percent)}</div>`;
  }).join('') || '<p class="note">No onboardings yet. Click “+ New”.</p>';
  $$('.inst').forEach(e => e.onclick = () => { S.cur = e.dataset.id; location.hash = S.cur; S.open.clear(); S.events = []; render(); refresh(true); });
}
function renderLog() {
  $('#log').innerHTML = S.events.slice().sort((a, b) => String(b.ts).localeCompare(String(a.ts))).slice(0, 40)
    .map(e => `<div><b>${esc(e.who)}</b> ${esc(e.stepId || '')} ${esc(e.what)}<br><span class="meta">${fmt(e.ts)}</span></div>`).join('') || '<p class="note">No activity yet.</p>';
}
function renderInst() {
  const a = document.activeElement;
  if (a && a.tagName === 'TEXTAREA' && a.dataset.dirty) return;   // don't clobber typing
  const I = curInst();
  if (!I) { $('#view').innerHTML = '<div class="card">Create an onboarding to start.</div>'; return; }
  const steps = instSteps(I.id).map(s => stepView(I, s)), P = progress(steps), T = S.catalog.tracks[I.track];
  const secs = []; steps.forEach(s => { let x = secs.find(z => z.name === s.section); if (!x) secs.push(x = {name: s.section, steps: []}); x.steps.push(s); });
  const queueable = st => st.filter(s => s.bot && !['queued', 'running'].includes(s.botQueue) && !['done', 'skipped'].includes(s.status)).length;
  const chips = STATUSES.filter(x => P.c[x]).map(x => `<span class="st s-${x}">${x.replace('_', ' ')}: ${P.c[x]}</span>`).join('')
    + QSTATES.filter(x => P.q[x]).map(x => `<span class="st q-${x}">bot ${x}: ${P.q[x]}</span>`).join('');
  let h = `<div class="card"><div class="flex between"><div><h2 style="margin:0">${esc(I.name)}</h2>
    <div class="meta">${esc(T ? T.title : I.track)}${I.atera ? ' · Atera customer ' + esc(I.atera) : ''} · created by ${esc(I.createdBy || '')} ${fmt(I.createdAt)} · last change ${esc(I.updatedBy || '')} ${fmt(I.updatedAt)}</div></div>
    <div class="flex"><button class="bot" data-q="all" ${queueable(steps) ? '' : 'disabled'}>Queue all bot steps (${queueable(steps)})</button>
    <button data-arch="1">${I.archived ? 'Unarchive' : 'Archive'}</button></div></div>
    ${bar(P.percent, true)}<div class="flex"><b>${P.complete} of ${P.total} steps complete (${P.percent}%)</b><span class="meta">done + skipped</span></div>
    <div class="chips">${chips}</div>
    ${T && T.desc ? `<p class="note">${esc(T.desc)}</p>` : ''}
    <details><summary class="note">Onboarding notes</summary>${notesHtml(I.notes || '', 'data-inst="notes"')}</details></div>`;
  for (const sec of secs) {
    const sp = progress(sec.steps), nq = queueable(sec.steps);
    h += `<div class="card sec"><div class="sechead"><h2>${esc(sec.name)}</h2><span class="meta">${sp.complete}/${sp.total}</span>
      <button class="bot small" data-q="sec" data-sec="${esc(sec.name)}" ${nq ? '' : 'disabled'}>Queue section for bot (${nq})</button></div>${bar(sp.percent)}`;
    let g = null;
    for (const s of sec.steps) { if (s.group !== g) { g = s.group; if (g) h += `<div class="grp">${esc(g)}</div>`; } h += stepHtml(s); }
    h += '</div>';
  }
  h += `<div class="card sec"><b>Add a step</b> <span class="note">(custom steps work in any onboarding)</span>
    <form id="addf" class="flex" style="margin-top:6px">
    <input name="title" placeholder="Step title / instruction" required maxlength="250" style="flex:2;min-width:220px">
    <input name="section" placeholder="Section" value="Custom" maxlength="120" style="width:140px">
    <select name="tag">${TAGS.map(t => `<option>${t}</option>`).join('')}</select>
    <textarea name="guide" placeholder="Click-by-click guide, one step per line (optional)" style="flex-basis:100%"></textarea>
    <button class="pri">Add step</button></form></div>`;
  $('#view').innerHTML = h; wire();
}
function stepHtml(s) {
  const k = s.id, open = S.open.has(k), tc = 't-' + s.tag.replace('+', '');
  const L = (t, a) => a && a.length ? `<h4>${t}</h4><ol>${a.map(x => `<li>${esc(x)}</li>`).join('')}</ol>` : '';
  const closed = s.status === 'done' || s.status === 'skipped';
  return `<div class="step" data-step="${esc(k)}"><div class="row">
    <input type="checkbox" data-chk="${esc(k)}" ${s.status === 'done' ? 'checked' : ''} title="Mark done" style="margin-top:3px">
    <span class="tag ${tc}">${esc(s.tag)}</span>
    <span class="t ${s.status === 'done' ? 'done' : s.status === 'skipped' ? 'skipped' : ''}" data-tog="${esc(k)}">${esc(s.title)} <span class="meta">${esc(k)}</span></span>
    <select class="stsel st s-${s.status}" data-stat="${esc(k)}">${STATUSES.map(x => `<option value="${x}" ${x === s.status ? 'selected' : ''}>${x.replace('_', ' ')}</option>`).join('')}</select>
    ${s.botQueue ? `<span class="st q-${esc(s.botQueue)}">bot ${esc(s.botQueue)}</span>` : ''}
    ${s.bot ? `<button class="bot small" data-q="one" data-step="${esc(k)}" ${['queued', 'running'].includes(s.botQueue) || closed ? 'disabled' : ''}>Queue for bot</button>` : ''}
    ${s.botQueue === 'queued' ? `<button class="small" data-unq="${esc(k)}">Unqueue</button>` : ''}</div>
    <div class="meta" style="margin-left:30px">${s.updatedBy ? `Last change: ${esc(s.updatedBy)} · ${fmt(s.updatedAt)}` : 'No changes yet'}${s.statusBy ? ` · status by ${esc(s.statusBy)} ${fmt(s.statusAt)}` : ''}${s.approvalRequired ? (s.approved ? ` · Approved by ${esc(s.approvedBy)}` : ' · needs approval before the bot commits') : ''}</div>
    <div class="det ${open ? 'open' : ''}">
      ${L('Click-by-click guide', s.guide)}
      ${s.bot ? L('What the bot does' + (s.auto ? ` <span class="meta">(${esc(AUTO_TXT[s.auto] || s.auto)})</span>` : ''), s.method) : ''}
      ${s.inputs && s.inputs.length ? `<h4>Inputs</h4><div>${s.inputs.map(esc).join(' · ')}</div>` : ''}
      ${s.done ? `<h4>Done when</h4><div>${esc(s.done)}</div>` : ''}
      ${s.human ? `<h4>Human / client input</h4><div>${esc(s.human)}</div>` : ''}
      ${s.template_note ? `<details><summary class="note">Original template note</summary><pre class="res">${esc(s.template_note)}</pre></details>` : ''}
      ${s.approvalRequired ? `<h4>Approval</h4><label><input type="checkbox" data-appr="${esc(k)}" ${s.approved ? 'checked' : ''}> I approve the bot to make this change / send this</label>` : ''}
      ${s.bot || s.botResult ? `<h4>Bot result</h4><pre class="res">${esc(s.botResult || '—')}</pre>` : ''}
      <h4>Notes</h4>${notesHtml(s.notes || '', `data-key="${esc(k)}"`)}
    </div></div>`;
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
const setStatus = (k, st) => act(() => patchStep(k, {status: st, statusBy: S.who, statusAt: nowIso()}, 'status → ' + st));
async function queueSteps(list) {
  for (const s of list) await patchStep(s.id, {botQueue: 'queued'}, 'queued for bot');
}
async function patchInst(patch, what) {
  const I = curInst();
  await S.store.update('instances', I, Object.assign({}, patch, {updatedBy: S.who, updatedAt: nowIso()}));
  await logEvent(I.id, '', what);
}
function wire() {
  const I = curInst();
  $$('[data-tog]').forEach(e => e.onclick = () => { const k = e.dataset.tog; S.open.has(k) ? S.open.delete(k) : S.open.add(k); e.closest('.step').querySelector('.det').classList.toggle('open'); });
  $$('[data-chk]').forEach(e => e.onchange = () => setStatus(e.dataset.chk, e.checked ? 'done' : 'todo'));
  $$('[data-stat]').forEach(e => e.onchange = () => setStatus(e.dataset.stat, e.value));
  $$('[data-appr]').forEach(e => e.onchange = () => act(() => patchStep(e.dataset.appr, {approved: e.checked, approvedBy: e.checked ? S.who : ''}, e.checked ? 'approved' : 'approval removed')));
  $$('[data-unq]').forEach(e => e.onclick = () => act(() => patchStep(e.dataset.unq, {botQueue: ''}, 'removed from bot queue')));
  $$('[data-q]').forEach(e => e.onclick = () => act(async () => {
    let list = instSteps(I.id).map(s => stepView(I, s)).filter(s => s.bot && !['queued', 'running'].includes(s.botQueue) && !['done', 'skipped'].includes(s.status));
    if (e.dataset.q === 'one') list = list.filter(s => s.id === e.dataset.step);
    if (e.dataset.q === 'sec') list = list.filter(s => s.section === e.dataset.sec);
    await queueSteps(list); setSync(`Queued ${list.length} step(s) for the bot`);
  }));
  $$('[data-arch]').forEach(e => e.onclick = () => act(() => patchInst({archived: !I.archived}, I.archived ? 'unarchived' : 'archived')));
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
async function createInstance(name, track, atera) {
  const T = S.catalog.tracks[track]; if (!T) throw new Error('unknown track');
  let base = slug(name), id = base + '-' + rid();
  const t = nowIso();
  await S.store.create('instances', {name, id, track, atera: atera || '', notes: '', archived: false, createdBy: S.who, createdAt: t, updatedBy: S.who, updatedAt: t});
  await S.store.createMany('steps', T.steps.map((s, i) => ({title: s.title, instanceId: id, id: s.id, sort: s.sort ?? i, section: s.section, group: s.group || null,
    tag: s.tag, auto: s.auto, approvalRequired: !!s.approval, approved: false, status: 'todo', botQueue: '', botResult: '', notes: '',
    custom: track === 'custom', detail: track === 'custom' ? {guide: s.guide, method: s.method, inputs: s.inputs, done: s.done, human: s.human} : null,
    updatedBy: '', updatedAt: ''})));
  await logEvent(id, '', `created instance (${track})`);
  return id;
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
  $('#newbtn').onclick = () => $('#newf').classList.toggle('hide');
  $('#showArchived').onchange = () => renderList();
  $('#newf').onsubmit = ev => { ev.preventDefault(); const d = Object.fromEntries(new FormData(ev.target)); $('#createbtn').disabled = true;
    act(async () => { const id = await createInstance(d.name.trim(), d.track, (d.atera || '').trim()); S.cur = id; location.hash = id; S.events = [];
      ev.target.reset(); ev.target.classList.add('hide'); }).finally(() => $('#createbtn').disabled = false); };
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
  wireAdmin();
  if (MOCK) {
    $('#mode').textContent = 'TEST MODE · in memory · nothing is saved'; $('#mode').classList.remove('hide');
    S.store = new MockStore(); S.who = 'Test User'; $('#user').textContent = S.who;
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
  S.who = Auth.name(); $('#user').textContent = S.who;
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
window.addEventListener('hashchange', () => { const h = decodeURIComponent(location.hash.slice(1)); if (h && h !== S.cur && S.instances.some(i => i.id === h)) { S.cur = h; S.events = []; refresh(true); } });
boot();
