/* Alpha CIS Onboarding - static SPA for GitHub Pages (v3 UI: client board with stage tracker, client page with Next up, Client & agreement and stage cards).
 * Sign-in: Microsoft 365 via MSAL (auth code + PKCE). Shared state: SharePoint lists via Microsoft Graph (delegated).
 * No localStorage for app state (MSAL keeps its own token cache). ?mock=1 = in-memory store for testing, no SharePoint.
 * Contains no secrets. */
'use strict';
const CFG = window.ONB_CONFIG || {};
const GRAPH = 'https://graph.microsoft.com/v1.0';
function mockAllowed() {
  const host = location.hostname;
  const local = host === 'localhost' || host === '127.0.0.1' || host === '[::1]' || host === '';
  return local || CFG.allowMock === true;
}
// Test mode is off on the live site unless config.js sets allowMock: true. It never loads SharePoint data.
const MOCK = mockAllowed() && (new URLSearchParams(location.search).get('mock') === '1' || window.ONB_FORCE_MOCK === true);
const STATUSES = ['todo', 'in_progress', 'needs_input', 'partial', 'done', 'skipped'];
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

// Visibility of a SharePoint list for the signed-in user.
// Graph's GET /sites/{id}/lists omits lists the user cannot read, so an empty result looks like "missing".
function classifyListVisibility({inCollection, probeStatus, knownId}) {
  if (inCollection || probeStatus === 200) return 'ok';
  if (probeStatus === 403) return 'forbidden';
  if (knownId) return 'notfound-known';
  if (probeStatus === 404) return 'notfound';
  return 'hidden';
}
function listsAccessState(accessByKey, isOwner, knownIdsConfigured) {
  const keys = Object.keys(accessByKey || {});
  const missing = keys.filter(k => accessByKey[k] !== 'ok');
  if (!missing.length) return 'ok';
  const allUnknown = missing.every(k => accessByKey[k] === 'notfound');
  const allKnownGone = missing.every(k => accessByKey[k] === 'notfound-known');
  if (knownIdsConfigured) {
    if (isOwner && allKnownGone) return 'missing-confirm';
    return 'no-access';
  }
  if (isOwner && allUnknown) return 'missing-create';
  return 'no-access';
}
function listsKnownConfigured() {
  return !!(CFG.listIds && Object.keys(CFG.lists || {}).every(k => CFG.listIds[k]));
}
function showAdmin(show) {
  const btn = $('#adminbtn'), panel = $('#admin');
  if (!btn || !panel) return;
  if (show) {
    btn.classList.remove('hide');
    btn.onclick = () => panel.classList.toggle('hide');
  } else {
    btn.classList.add('hide');
    panel.classList.add('hide');
  }
}
const LISTS_NO_ACCESS = "You don't have access to the onboarding lists yet. Ask Allen (a site owner) to give you Edit access to the AlphaCIS SharePoint site's onboarding lists.";

// ---------- Graph store ----------
class GraphStore {
  constructor(auth) { this.auth = auth; this.siteId = null; this.listIds = {}; this.missingCols = []; this.listAccess = {}; this.isOwner = false; }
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
  async reqStatus(method, path, extra = {}) {
    const token = await this.auth.token(extra.scopes || CFG.scopes);
    const headers = {Authorization: 'Bearer ' + token, Accept: 'application/json'};
    const r = await fetch(path.startsWith('http') ? path : GRAPH + path, {method, headers, cache: 'no-store'});
    const j = await r.json().catch(() => ({}));
    return {status: r.status, json: j};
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
  async findList(sid, k, visible) {
    const name = CFG.lists[k], knownId = CFG.listIds && CFG.listIds[k];
    const hit = (visible || []).find(x => x.displayName === name || x.name === name || (knownId && x.id === knownId));
    if (hit) return {id: hit.id, displayName: hit.displayName, name: hit.name, status: 200, inCollection: true};
    const refs = [];
    if (knownId) refs.push(knownId);
    if (name && name !== knownId) refs.push(name);
    let last = 0;
    for (const ref of refs) {
      const r = await this.reqStatus('GET', `/sites/${sid}/lists/${encodeURIComponent(ref)}?$select=id,displayName,name`);
      last = r.status;
      if (r.status === 200 && r.json && r.json.id) return {id: r.json.id, displayName: r.json.displayName, name: r.json.name, status: 200, inCollection: false};
      if (r.status === 403) return {status: 403, blocked: true};
    }
    return {status: last || 0};
  }
  async resolveLists() {
    const sid = await this.site();
    this.listIds = {}; this.listAccess = {};
    let visible = [];
    try { visible = await this.all(`/sites/${sid}/lists?$select=id,displayName,name`); }
    catch (e) { if (e.status !== 403) throw e; }
    for (const k of Object.keys(CFG.lists)) {
      const found = await this.findList(sid, k, visible);
      const knownId = CFG.listIds && CFG.listIds[k];
      const vis = classifyListVisibility({inCollection: !!(found && found.id && found.inCollection), probeStatus: found && found.id ? 200 : (found && found.status) || 0, knownId});
      this.listAccess[k] = vis;
      if (found && found.id) this.listIds[k] = found.id;
    }
    const missing = Object.keys(CFG.lists).filter(k => !this.listIds[k]);
    if (!missing.length) await this.resolveColumns();
    return missing;
  }
  async isSiteOwner() {
    const host = CFG.siteHostname;
    if (!host || !this.auth || !this.auth.tokenSilentOnly) return false;
    const web = 'https://' + host + ((!CFG.sitePath || CFG.sitePath === '/') ? '' : CFG.sitePath);
    const scopes = ['https://' + host + '/AllSites.Manage', 'https://' + host + '/AllSites.Write', 'https://' + host + '/.default'];
    let token = null;
    for (const s of scopes) { token = await this.auth.tokenSilentOnly([s]); if (token) break; }
    if (!token) return false;
    const hdr = {Authorization: 'Bearer ' + token, Accept: 'application/json;odata=nometadata'};
    try {
      const r = await fetch(web + '/_api/web/currentuser?$select=IsSiteAdmin', {headers: hdr, cache: 'no-store'});
      if (r.ok) { const j = await r.json(); if (j.IsSiteAdmin) return true; }
    } catch {}
    try {
      const r = await fetch(web + '/_api/web/effectivebasepermissions', {headers: hdr, cache: 'no-store'});
      if (r.ok) {
        const j = await r.json();
        const perms = j.EffectiveBasePermissions || j;
        const low = Number(perms.Low != null ? perms.Low : 0) >>> 0;
        if ((low & 0x40000) || (low & 0x800)) return true;   // ManageWeb or ManageLists
      }
    } catch {}
    return false;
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
  // Remove ONE onboarding from this tool: its steps, events and the instance row, in the three onboarding lists only (the signed-in user's token).
  // Never touches Atera, QuickBooks or Cynet, and never the shared name directory or any other client.
  async removeInstance(instanceId) {
    if (!instanceId || String(instanceId).startsWith('_')) throw new Error('Refused: that is not a client onboarding.');
    const q = k => `fields/${fld(k, 'OnbInstanceId')} eq '${String(instanceId).replace(/'/g, "''")}'`;
    const plan = [['steps', await this.items('steps', q('steps'))], ['events', await this.items('events', q('events'))], ['instances', await this.items('instances', q('instances'))]];
    if (plan[2][1].length !== 1) throw new Error(`Expected exactly one onboarding with this id, found ${plan[2][1].length}. Nothing was removed.`);
    const counts = {};
    for (const [kind, rows] of plan) {   // steps and events first, the instance row last (a half-finished removal can simply be run again)
      counts[kind] = rows.length;
      for (let i = 0; i < rows.length; i += 20) {
        const body = {requests: rows.slice(i, i + 20).map((r, n) => ({id: String(n + 1), method: 'DELETE', url: this.lp(kind) + '/items/' + r.itemId}))};
        const j = await this.req('POST', '/$batch', body);
        const bad = (j.responses || []).filter(r => r.status >= 300 && r.status !== 404);
        if (bad.length) throw new Error(`${bad.length} item(s) could not be removed (${(bad[0].body && bad[0].body.error && bad[0].body.error.message) || bad[0].status}). Run it again to finish.`);
      }
    }
    return counts;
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
      const found = await this.findList(sid, k, lists);
      let l = found && found.id ? found : lists.find(x => x.displayName === name || x.name === name);
      if (found && found.blocked) {
        log(`List ${name} already exists or is hidden from this account; will not create a duplicate.`);
        throw new Error('Refusing to create ' + name + ' because a list with that name may already exist. Grant access to the existing lists instead of creating new ones.');
      }
      if (l) {
        log(`List ${name} already exists; will not create a duplicate.`);
      } else {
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
  async removeInstance(instanceId) {
    if (!instanceId || String(instanceId).startsWith('_')) throw new Error('Refused: that is not a client onboarding.');
    const counts = {};
    for (const k of ['steps', 'events', 'instances']) { const key = k === 'instances' ? 'id' : 'instanceId'; const n0 = this.db[k].length; this.db[k] = this.db[k].filter(x => x[key] !== instanceId); counts[k] = n0 - this.db[k].length; }
    return counts;
  }
  async update(kind, obj, patch) {
    const o = this.db[kind].find(x => x.itemId === obj.itemId);
    if (!o) throw new Error('not found');
    if (obj.etag && o.etag !== obj.etag) throw new ConflictError('Changed by someone else');
    Object.assign(o, patch); o.etag = '"' + (parseInt(o.etag.slice(1)) + 1) + '"';
  }
}

// ---------- auth ----------
const Auth = {
  app: null, account: null, denied: null, rejected: null, _relogin: null,
  // One consistent authority for the PCA config only. Do not pass authority on login or silent requests:
  // a cached account's environment may be login.windows.net, and a per-request authority causes authority_mismatch.
  authority() {
    const tid = String(CFG.tenantId || '');
    if (!tid || /YOUR_/i.test(tid) || /^(common|organizations|consumers)$/i.test(tid)) {
      throw new Error('Tenant ID must be locked to the Alpha CIS directory (not common/organizations).');
    }
    return 'https://login.microsoftonline.com/' + tid;
  },
  request(scopes) { return {scopes}; },
  isRecoverableAuthError(e) { return isRecoverableAuthError(e); },
  async init() {
    this.denied = null; this.rejected = null; this._relogin = null;
    this.app = new msal.PublicClientApplication({
      auth: {
        clientId: CFG.clientId,
        authority: this.authority(),
        redirectUri: CFG.redirectUri || (location.origin + location.pathname),
        clientCapabilities: ['CP1']
      },
      cache: {cacheLocation: 'localStorage'}   // MSAL token cache only; app state is never stored locally
    });
    await this.app.initialize();
    const r = await this.app.handleRedirectPromise();
    const accounts = this.app.getAllAccounts() || [];
    const cand = (r && r.account) || accounts.find(a => accountAllowed(a).ok) || accounts[0] || null;
    if (!cand) { this.account = null; return null; }
    const gate = accountAllowed(cand);
    if (!gate.ok) {
      this.denied = gate; this.rejected = cand; this.account = null;
      try { this.app.setActiveAccount(null); } catch {}
      return null;
    }
    this.account = cand;
    this.app.setActiveAccount(this.account);
    return this.account;
  },
  login() { return this.app.loginRedirect(this.request(CFG.scopes)); },
  logout() { return this.app.logoutRedirect({account: this.account || this.rejected}); },
  async clearMsalCache() {
    try { if (this.app && typeof this.app.clearCache === 'function') await this.app.clearCache(); } catch {}
    try {
      const accs = (this.app && this.app.getAllAccounts && this.app.getAllAccounts()) || [];
      for (const a of accs) {
        try { if (this.app.getTokenCache) await this.app.getTokenCache().removeAccount(a); } catch {}
      }
    } catch {}
    wipeMsalStorage();
    this.account = null; this.rejected = null;
    try { if (this.app) this.app.setActiveAccount(null); } catch {}
  },
  async relogin() {
    if (this._relogin) return this._relogin;
    this._relogin = (async () => {
      await this.clearMsalCache();
      return this.login();
    })();
    return this._relogin;
  },
  async token(scopes) {
    if (!this.account || !accountAllowed(this.account).ok) {
      await this.relogin();
      throw new Error('Not signed in with an allowed Alpha CIS account.');
    }
    try {
      const res = await this.app.acquireTokenSilent(Object.assign(this.request(scopes), {account: this.account}));
      if (!tokenFromTenant(res)) {
        await this.relogin();
        throw new Error('The sign-in token is not from the Alpha CIS tenant.');
      }
      return res.accessToken;
    } catch (e) {
      if (isRecoverableAuthError(e)) { await this.relogin(); }
      throw e;
    }
  },
  // Silent-only: never redirect or prompt for extra scopes (used to detect site-owner rights).
  async tokenSilentOnly(scopes) {
    if (!this.app || !this.account) return null;
    try {
      const res = await this.app.acquireTokenSilent(Object.assign(this.request(scopes), {account: this.account}));
      return res && res.accessToken || null;
    } catch { return null; }
  },
  name() { return this.account ? (this.account.name || this.account.username) : 'unknown'; }
};

function isRecoverableAuthError(e) {
  if (!e) return false;
  if (typeof msal !== 'undefined' && msal.InteractionRequiredAuthError && e instanceof msal.InteractionRequiredAuthError) return true;
  const code = String((e && (e.errorCode || e.code)) || '').toLowerCase();
  const msg = String((e && (e.errorMessage || e.message)) || '').toLowerCase();
  const keys = ['authority_mismatch', 'interaction_required', 'login_required', 'consent_required', 'no_account', 'no_tokens_found', 'silent_sso_error'];
  return keys.some(k => code === k || code.includes(k) || msg.includes(k) || msg.includes(k.replace(/_/g, ' ')));
}
function wipeMsalStorage() {
  if (typeof localStorage === 'undefined') return;
  const cid = String((typeof CFG !== 'undefined' && CFG.clientId) || '');
  for (const store of [localStorage, typeof sessionStorage !== 'undefined' ? sessionStorage : null].filter(Boolean)) {
    const keys = [];
    for (let i = 0; i < store.length; i++) {
      const k = store.key(i);
      if (!k) continue;
      const lk = k.toLowerCase();
      if (lk.startsWith('msal.') || lk.indexOf('msal') !== -1 || (cid && k.indexOf(cid) !== -1)) keys.push(k);
    }
    keys.forEach(k => store.removeItem(k));
  }
}

function jwtPayload(tok) {
  try {
    const p = String(tok || '').split('.')[1] || '';
    const pad = p + '='.repeat((4 - p.length % 4) % 4);
    return JSON.parse(atob(pad.replace(/-/g, '+').replace(/_/g, '/')));
  } catch { return null; }
}
function tokenFromTenant(res) {
  const expected = String(CFG.tenantId || '').toLowerCase();
  if (!expected) return false;
  const tid = String((res && res.tenantId) || (res && res.account && res.account.tenantId) || (res && res.idTokenClaims && res.idTokenClaims.tid) || '').toLowerCase();
  const access = res && res.accessToken;
  const claims = access ? jwtPayload(access) : null;
  const jwtTid = claims && claims.tid ? String(claims.tid).toLowerCase() : '';
  if ((tid && tid !== expected) || (jwtTid && jwtTid !== expected)) return false;
  if (claims && claims.iss && !String(claims.iss).toLowerCase().includes(expected)) return false;
  // Require a visible tenant id on the result or the access token.
  return !!(tid === expected || jwtTid === expected);
}

// ---------- app state ----------
const S = {open: {}, draft: null, store: null, catalog: null, who: 'unknown', instances: [], steps: [], events: [], cur: null, tog: new Map(), showArch: false, legacy: null, timer: null, presenceTimer: null, refreshing: null, busy: false};

function configured() {
  const bad = v => !v || /YOUR_/.test(v);
  return !(bad(CFG.tenantId) || bad(CFG.clientId) || bad(CFG.siteHostname) || bad(CFG.sitePath));
}
function screen(html) { $('#app').classList.add('hide'); const s = $('#screen'); s.classList.remove('hide'); s.innerHTML = html; }
function showApp() { $('#screen').classList.add('hide'); $('#app').classList.remove('hide'); }
function banner(t, err) { const b = $('#banner'); if (!t) { b.classList.add('hide'); return; } b.textContent = t; b.className = err ? 'err' : ''; }
function setSync(t) { $('#sync').textContent = t; }


const NOTE_HEAD = /\[(\d{4}-\d{2}-\d{2}T[^\]]*?Z) ([^\]]+)\] ?/g;
const PRESENCE_LINE = /^Guide presence:\s*viewed=\S+(?:\s+refresh=\S+)?\s*$/gmi;
function stripPresence(raw) {
  return String(raw || '').replace(PRESENCE_LINE, '').replace(/\n{3,}/g, '\n\n').replace(/^\n+|\n+$/g, '');
}
function presenceOf(notes) {
  const re = /^Guide presence:\s*viewed=(\S+)(?:\s+refresh=(\S+))?\s*$/gmi;
  let m, last = null;
  while ((m = re.exec(String(notes || '')))) last = m;
  const refresh = last && last[2] && !/^(none|-)?$/i.test(last[2]) ? last[2] : '';
  return {viewed: last ? last[1] : '', refresh};
}
function writePresenceLine(notes, viewed, refresh) {
  const cur = presenceOf(notes);
  const v = viewed || cur.viewed;
  const r = refresh === undefined || refresh === null ? cur.refresh : refresh;
  if (!v) return notes || '';
  const line = 'Guide presence: viewed=' + v + (r ? ' refresh=' + r : '');
  const raw = String(notes || '');
  if (PRESENCE_LINE.test(raw)) {
    PRESENCE_LINE.lastIndex = 0;
    return raw.replace(/^Guide presence:\s*viewed=\S+(?:\s+refresh=\S+)?\s*$/gmi, line);
  }
  return raw.replace(/\s+$/, '') + (raw.trim() ? '\n' : '') + line;
}
function parseNotes(raw) {
  const s = stripPresence(raw);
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
  const entries = visibleNoteEntries(notes);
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
const AGENT_PARTIAL_IDS = {'nc-4.2': 1, 'nc-3.agents': 1};
// Allen, Dec 8 2026: the Cynet track (group + token + install script, push to the client's Atera machines, Cynet check-in count) runs ANYTIME. It does not
// wait for earlier steps or sections and nothing else waits for it. It needs only the Atera customer link and its own earlier Cynet step; nc-3.2 (M365
// integration) keeps its guide place but still needs the group. Must match CYNET_TRACK / CYNET_AFTER / MAIN_AFTER_CYNET in bot/botctl.py.
const ANYTIME_IDS = {'nc-3.1': 1, 'nc-3.3': 1, 'nc-3.agents': 1, 'nc-3.data': 1};   // nc-3.data (NB-44, Atera data check) is a parallel check too: it waits only for the Atera link
const ANYTIME_AFTER = {'nc-3.3': ['nc-3.1'], 'nc-3.agents': ['nc-3.3']};
const MAIN_AFTER_ANYTIME = {'nc-3.2': ['nc-3.1']};
const ANYTIME_WAIT_FOR = {'nc-3.1': 'the Cynet group', 'nc-3.3': 'the Cynet push'};
const anytimeOn = (inst, rows) => !!inst && inst.track === 'new-client' && !!rows && (cynetHiddenFor(inst) ? rows.has('nc-3.data') : rows.has('nc-3.agents'));   // older 39-step onboardings keep the old order; Best Fit IT: Cynet rows ignored, nc-3.data stays parallel

// ---------- Cynet only for clients that are NOT Best Fit IT (Allen, Dec 16 2026, 3:36 PM ET) ----------
// Best Fit IT = the instance note line 'Company / brand: Best Fit IT' (latest wins; see brandOf). No such line = Alpha CIS = not Best Fit IT.
// For a Best Fit IT client the tool behaves exactly as after the Dec 16 removal (commit 31eaa52): the Cynet step rows stay in SharePoint
// untouched but are ignored (hidden, left out of progress, order, section completion), and Cynet buttons, toggles, columns and text are not shown.
// Every other client (Alpha CIS, or no brand line), including clients added later, gets the full Cynet portion back.
const cynetHiddenFor = I => !!I && brandOf(I) === 'Best Fit IT';
const CYNET_STEPS = new Set(['nc-3.1', 'nc-3.2', 'nc-3.3', 'nc-3.agents', 'nc-6.2', 'ne-7']);
const RETIRED_TEXT = /cynet/i;
const curCynetHidden = () => { try { return cynetHiddenFor(curInst()); } catch { return false; } };   // no open client (or a unit test that loads only these functions) = show everything
function visibleNoteEntries(notes) {   // display only, Best Fit IT clients: drop lines that mention Cynet (stored text unchanged)
  const es = parseNotes(notes);
  if (!curCynetHidden()) return es;
  return es.map(e => Object.assign({}, e, {text: String(e.text || '').split('\\n').filter(l => !RETIRED_TEXT.test(l)).join('\\n')}))
    .filter(e => e.text.trim() && !RETIRED_TEXT.test(e.text));
}
const BFIT_REPORTS = {"title": "Schedule monthly reports: Atera (System at a Glance, Customer Health, Agent Health)", "method": ["Computer-use: Atera > Reports > schedule the three reports monthly on the 1st for the customer. The recipient (primary contact/boss) is an outgoing-mail setting: HELD (not covered by auto-approval): the bot prepares it and the user ticks Approved before saving the schedule.", "Prepare the schedules and set needs_input with the recipient; save only after the approval tick."], "guide": ["Atera > Reports > System at a Glance > Schedule > Monthly, day 1 > recipient = primary contact.", "Repeat for Customer Health and Agent Health."], "done": "3 Atera reports are scheduled for the 1st of every month."};
const BFIT_NC42_METHOD = ["python3 bot/botctl.py agent-rollout <instance> --step nc-4.2 --write-detail (uses atera_check.py customer <atera_customer_id> for the verified Atera agent count and the per-machine list). Never write to Atera. --write-detail only updates the step Detail.", "Expected count is 'Machines supported' from the onboarding's Client & agreement notes.", "Zero Atera agents: leave the step as todo. The customer watcher re-checks while someone has the guide open, or when they click Refresh. Do not set needs_input and do not message anyone.", "At least one verified Atera agent is enough to continue: set status partial with result 'Atera x/N'. Later steps may start.", "Do not re-queue or re-run this step on a Grok runner cycle. The customer watcher recounts Atera while someone has the guide open (or after Refresh) and writes the machine list with --write-detail --apply-status; a partial step becomes done when the Atera count reaches N. Mention done in the run summary only if you see that status change. Do not message anyone on a recount that stays partial."];
const noCynetLines = a => Array.isArray(a) ? a.filter(x => !RETIRED_TEXT.test(String(x))) : a;
// Cynet push (Dec 8 2026). Per-client toggle 'Grokbot pushes Cynet: On/Off' = instance note line, latest wins, DEFAULT OFF. Master kill switch ONB_CYNET_PUSH=off (Grokbot
// mirrors it into the '_settings' row) overrides every client. Off / paused = manual install: nc-3.3 is one checkbox per Atera machine (Grokbot keeps the list current),
// Grokbot never pushes, and the step completes when every box is Done or N/A. Must match cynet_manual() in bot/botctl.py.
const CYNET_PUSH_RE = /Grokbot pushes Cynet:\s*(on|off)\b/gi;
function cynetPushFlag(I) {
  let last = 'off'; const re = new RegExp(CYNET_PUSH_RE.source, 'gi'); let m; const notes = String((I && I.notes) || '');
  while ((m = re.exec(notes))) last = m[1].toLowerCase();
  return last === 'on';
}
const cynetMasterOff = () => { const r = (S.steps || []).find(x => x.instanceId === '_settings' && x.id === 'cynet-push'); return !!r && String(r.notes || '').trim() === 'off'; };
const cynetManualOf = I => cynetMasterOff() || !cynetPushFlag(I);
function cynetToggleHtml(I, noPush) {
  const master = cynetMasterOff(), ok = policyNow().ok, on = cynetPushFlag(I) && !master;
  return `<label class="check autorun"><input type="checkbox" data-cynetpush="1"${on ? ' checked' : ''}${master || !ok ? ' disabled' : ''}> Grokbot pushes Cynet: ${master ? 'Off (paused for all clients)' : on ? 'On' : 'Off'}</label>`
    + `<div class="sm mute">${master ? 'Cynet push is paused for every client (master switch). Install by hand and tick each machine on the Cynet push step.' : !ok ? 'Only @alphacis.com users and tenant guests can change this.' : on ? 'Grokbot may install Cynet on this client\'s Atera machines.' : 'Off: the team installs Cynet by hand. The Cynet push step shows one checkbox per Atera machine.'}</div>`
    + (noPush ? '' : cynetPushPanelHtml(I));
}


// ---------- Atera data check (NB-44, Dec 11 2026): nc-3.data ----------
// Checklist (catalog): contacts (auto, Atera API), pw-m365 / pw-firewall / pw-nas / pw-domain / pw-wifi (the runner reads the Passwords tab in the box browser, titles and usernames ONLY,
// and calls `botctl atera-data-apply`). The team can also tick or N/A any item. Status follows the checklist (bot/botctl.py atera_data_sync): Partial while some items are ticked or N/A,
// Done when every item is. The button below only queues the check (botQueue='queued' + Detail.check_request); it does not touch Atera itself.
function ateraDataState(I) {
  const s = instSteps(I.id).find(r => r.id === DATA_STEP), out = {s, why: ''};
  if (!s) { out.why = 'This onboarding has no Atera data step.'; return out; }
  const d = detailObj(s);
  out.d = d; out.check = d.data_check || {};
  if (!policyNow().ok) out.why = 'Only signed-in @alphacis.com users and tenant guests can queue the check.';
  else if (!ateraLinked(I)) out.why = 'No Atera customer is linked yet.';
  else if ((s.status || 'todo') === 'skipped') out.why = 'This step is marked N/A for this client.';
  else if (s.botQueue === 'queued') out.why = 'A check is already queued: Grokbot reads the Passwords tab on its next cycle.';
  else if (s.botQueue === 'running') out.why = 'Grokbot is reading the Passwords tab right now.';
  else if (s.botQueue === 'paused') out.why = 'This step is paused: resume it first.';
  return out;
}
function ateraDataPanelHtml(I, v) {
  const A = ateraDataState(I); if (!A.s) return '';
  const items = checklistItems(v), st = checklistState(A.s), done = items.filter(it => st[it.id] === 'done').length, na = items.filter(it => st[it.id] === 'skipped').length;
  const c = A.check, pw = c.passwords || {}, ct = c.contacts || {}, at = c.attachments || {};
  const when = c.checked_at ? `Passwords tab last read ${esc(fmtSeen(c.checked_at) || '')} (${esc(String(pw.entries_seen != null ? pw.entries_seen : 0))} entr${pw.entries_seen === 1 ? 'y' : 'ies'} seen, names and usernames only).` : 'The Passwords tab has not been read yet.';
  const att = at.count != null ? ` Attachments tab: ${esc(String(at.count))} file${at.count === 1 ? '' : 's'} (count only).` : '';
  const cont = ct.total != null ? ` Atera lists ${esc(String(ct.total))} contact${ct.total === 1 ? '' : 's'}, ${esc(String(ct.primary || 0))} marked as the contact person.${ct.main_contact ? ' The main contact line was filled from ' + (ct.main_contact === 'primary' ? 'the one marked as the contact person' : 'the first contact listed (none is marked)') + '.' : ''}` : '';
  const err = A.s.botQueue === 'failed' ? `<div class="sm"><span class="pill p-warn">Last check did not run</span> ${esc(String((A.s.botResult || '').replace(/^Atera data check did not run:\s*/, '')).slice(0, 160))}</div>` : '';
  const q = A.s.botQueue === 'queued' ? '<div class="sm"><span class="pill p-blue">Check queued</span> Grokbot reads the Passwords tab on its next cycle.</div>' : A.s.botQueue === 'running' ? '<div class="sm"><span class="pill p-blue">Checking</span> Grokbot is reading the Passwords tab.</div>' : '';
  return `<div class="cpush adata"><div><button type="button" class="pri" data-adata="check"${A.why ? ' disabled' : ''} title="${esc(A.why || 'Queue a check: Grokbot reads this customer\'s Passwords tab (names and usernames only, never the passwords) and counts the Attachments tab in the browser, and ticks what it finds')}">Check Atera data now</button> <span class="sm"><b>${done + na} of ${items.length}</b> items ticked or N/A${na ? ` (${na} N/A)` : ''}</span></div>`
    + `<div class="sm mute">${A.why ? esc(A.why) + ' ' : ''}${when}${att}${cont} Grokbot never sees a password. Contacts are re-checked every hour; the Passwords and Attachments tabs are re-read automatically at most every 6 hours (business hours) until every item is ticked or N/A.</div>${q}${err}</div>`;
}
async function requestAteraDataCheck(I) {
  await act(async () => {
    const A = ateraDataState(I); if (A.why) throw new Error(A.why);
    const d = Object.assign({}, A.d, {check_request: {by: S.who, email: S.email, at: nowIso()}});
    S.open['t-' + DATA_STEP] = true;
    await patchStep(DATA_STEP, {botQueue: 'queued', detail: d, notes: appendNote(A.s.notes, `Atera data check requested by ${S.who}.`)}, `Atera data check requested by ${S.who}`);
    toast('Check queued. Grokbot reads the Passwords tab on its next cycle.');
  });
}

// ---------- On-demand Cynet push (NB-43, Dec 9 2026) ----------
// A person confirms, in a dialog that names the client and lists the exact devices, and the guide writes a push request into nc-3.3's Detail.push_request
// (+ a step note and an activity event) and queues nc-3.3 for Grokbot. It is a ONE-OFF: it works while the client's 'Grokbot pushes Cynet' toggle is Off and does not
// change the toggle. The master switch (ONB_CYNET_PUSH=off) still blocks it. Grokbot (botctl cynet-targets) pushes only the requested devices that Atera still shows and that
// are not yet in the client's Cynet group, then clears the request (cynet-push-done). Must match cynet_push_request() / cynet_targets_cmd() in bot/botctl.py.
const cpNorm = x => String(x || '').toLowerCase().replace(/[^a-z0-9]+/g, '');
const cpItemId = n => 'm-' + (cpNorm(n).slice(0, 60) || 'machine');
function cynetPushState(I) {
  const rows = I ? instSteps(I.id) : [], by = id => rows.find(r => r.id === id);
  const s1 = by('nc-3.1'), s3 = by('nc-3.3'), sa = by('nc-3.agents');
  const out = {s3, candidates: [], req: null, why: '', master: cynetMasterOff()};
  if (!I || I.track !== 'new-client' || !s3) { out.why = 'This onboarding has no Cynet push step.'; return out; }
  const d3 = detailObj(s3), pushed = (d3.pushed && typeof d3.pushed === 'object') ? d3.pushed : {}, ck = checklistState(s3);
  const req = d3.push_request && d3.push_request.status === 'pending' ? d3.push_request : null;
  out.req = req; out.pushed = pushed;
  const got = sa ? machinesFrom(sa) : null; let list = got && got.machines && got.machines.length ? got.machines.filter(m => m.atera === true).map(m => ({machine: m.machine, online: m.online, cynet: m.cynet === true})) : [];
  if (!list.length && Array.isArray(d3.checklist_items)) list = d3.checklist_items.map(it => ({machine: it.label, online: null, cynet: false}));
  out.total = list.length;
  out.candidates = list.filter(m => m.machine && !m.cynet && ck[cpItemId(m.machine)] !== 'done' && ck[cpItemId(m.machine)] !== 'skipped');
  const ok = policyNow().ok, st1 = s1 ? (s1.status || 'todo') : 'todo';
  if (!ok) out.why = 'Only signed-in @alphacis.com users and tenant guests can push Cynet.';
  else if (out.master) out.why = 'Cynet push disabled: the master switch is off for every client.';
  else if (!ateraLinked(I)) out.why = 'No Atera customer is linked yet, so there are no machines to push to.';
  else if ((s3.status || 'todo') === 'skipped') out.why = 'The Cynet push step is marked N/A for this client.';
  else if (st1 !== 'done') out.why = 'The Cynet group and install script (nc-3.1) are not done yet' + (st1 === 'needs_input' ? ' (it needs input, see its result)' : '') + '.';
  else if (d3.cynet_script_ready !== true) out.why = 'The install script is missing or not confirmed yet. Grokbot generates it in nc-3.1 and checks every minute.';
  else if (req || (s3.botQueue === 'running' && d3.push_request)) out.why = 'A push is already pending' + (req ? ` (requested by ${req.by || 'someone'} for ${(req.devices || []).length} device${(req.devices || []).length === 1 ? '' : 's'}).` : '.');
  else if (!out.total) out.why = 'Atera shows no machines for this client yet.';
  else if (!out.candidates.length) out.why = 'Every Atera machine is already in Cynet or ticked Done / N/A.';
  return out;
}
function cynetPushPanelHtml(I) {
  const P = cynetPushState(I);
  if (!P.s3) return '';
  const n = P.candidates.length, dis = !!P.why;
  const pend = P.req ? `<div class="sm"><span class="pill p-blue">Push requested</span> ${esc(P.req.by || '')} asked for ${(P.req.devices || []).length} device${(P.req.devices || []).length === 1 ? '' : 's'} (${esc(fmtSeen(P.req.at) || '')}). Grokbot runs it through Atera on its next cycle and clears this when done.</div>` : '';
  const last = detailObj(P.s3).push_last;
  const lastH = last && last.at ? `<div class="sm mute">Last on-demand push: ${esc(fmtSeen(last.at) || '')}, ${esc(String((last.devices || []).length))} device(s) ${last.ok === false ? '(did not complete: ' + esc(last.reason || '') + ')' : '(pushed; waiting for the Cynet check-in)'}.</div>` : '';
  return `<div class="cpush"><div><button type="button" class="pri" data-cpush="*"${dis ? ' disabled' : ''} title="${esc(dis ? P.why : 'Run the Cynet installer on this client\'s machines through Atera, after you confirm')}">Push Cynet now${!dis ? ` (${n})` : ''}</button></div>`
    + `<div class="sm mute">${dis ? esc(P.why) : `Runs the Cynet installer through Atera on the ${n} machine${n === 1 ? '' : 's'} not yet in Cynet. You see the exact list and confirm first; nothing runs before that. A one-off: the toggle above stays as it is.`}</div>${pend}${lastH}</div>`;
}
const ateraLinked = i => /^\d+$/.test(String((i && i.atera) || '').trim());
const DATA_STEP = 'nc-3.data', DATA_PARTIAL_IDS = {'nc-3.data': 1};   // checklist check: Partial while some items are ticked, Done when every item is ticked or N/A; partial counts as complete
const isAgentPartial = (id, st) => st === 'partial' && !!(AGENT_PARTIAL_IDS[id] || DATA_PARTIAL_IDS[id]);
const FIN = (st, id) => st === 'done' || st === 'skipped' || isAgentPartial(id, st);  // only agent-check partials unblock the next step

function detailObj(s) {
  const d = s && s.detail;
  if (!d) return {};
  if (typeof d === 'object') return Object.assign({}, d);
  try { return JSON.parse(d) || {}; } catch { return {}; }
}
function checklistItems(v) {
  const list = (v && (v.checklist || (v.def && v.def.checklist))) || [];
  const extra = v && v.manualInstall ? detailObj(v).checklist_items : null;   // per-instance items (Cynet manual install: one per Atera machine)
  return (Array.isArray(list) ? list : []).concat(Array.isArray(extra) ? extra : []).filter(it => it && it.id && it.label);
}
function checklistState(s) {
  const ch = detailObj(s).checklist;
  return (ch && typeof ch === 'object' && !Array.isArray(ch)) ? ch : {};
}
function checklistProgress(v, s) {
  const items = checklistItems(v);
  if (!items.length) return null;
  const st = checklistState(s || v);
  let done = 0, na = 0, open = 0;
  for (const it of items) {
    if (st[it.id] === 'done') done++;
    else if (st[it.id] === 'skipped') na++;
    else open++;
  }
  return {total: items.length, done, na, open, items, state: st};
}
function checklistOpen(v, s) { const p = checklistProgress(v, s); return p ? p.items.filter(it => p.state[it.id] !== 'done' && p.state[it.id] !== 'skipped') : []; }
function checklistHtml(v) {
  const prog = checklistProgress(v);
  if (!prog) return '';
  const groups = [];
  for (const it of prog.items) {
    const g = it.group || 'Checklist';
    if (!groups.length || groups[groups.length - 1].title !== g) groups.push({title: g, items: []});
    groups[groups.length - 1].items.push(it);
  }
  const mid = groups.map(g => {
    const rows = g.items.map(it => {
      const st = prog.state[it.id] || '';
      const cls = st === 'done' ? 'ck-done' : st === 'skipped' ? 'ck-na' : '';
      const pill = st === 'done' ? '<span class="pill p-ok">Done</span>' : st === 'skipped' ? '<span class="pill">N/A</span>' : '';
      const acts = st === 'done' || st === 'skipped'
        ? `${pill}<button type="button" class="small" data-ck="${esc(v.id)}" data-item="${esc(it.id)}" data-v="todo">Reopen</button>`
        : `<button type="button" class="small pri" data-ck="${esc(v.id)}" data-item="${esc(it.id)}" data-v="done">Done</button>`
          + `<button type="button" class="small" data-ck="${esc(v.id)}" data-item="${esc(it.id)}" data-v="skipped" title="N/A or skip if this is not available or not required">N/A / Skip</button>`;
      let cp = '', cpPill = '';
      if (v.id === 'nc-3.3' && it.id.startsWith('m-')) {
        const I0 = curInst(), P = I0 ? cynetPushState(I0) : null;
        if (P && !st) {
          const can = P.candidates.some(c => c.machine === it.label), pt = P.pushed && P.pushed[it.label];
          if (pt) cpPill = `<span class="pill p-blue" title="Cynet was pushed; the box ticks itself after the Cynet check-in sees this machine">Pushed ${esc(fmtSeen(pt) || '')}, waiting for check-in</span> `;
          cp = `<button type="button" class="small" data-cpush="${esc(it.label)}"${P.why || !can ? ' disabled' : ''} title="${esc(P.why || (can ? 'Push Cynet to ' + it.label + ' through Atera (you confirm first)' : 'Already in Cynet'))}">Push</button>`;
        }
      }
      return `<div class="check-item ${cls}"><div><span class="ck-label">${esc(it.label)}</span>${it.na_hint ? `<span class="hint">${esc(it.na_hint)}</span>` : ''}</div><div class="ck-acts">${cpPill}${cp}${acts}</div></div>`;
    }).join('');
    return `<div class="checklist"><h3>${esc(g.title)}</h3>${rows}</div>`;
  }).join('');
  const left = prog.open ? `${prog.open} left — mark each Done or N/A. N/A items do not block this step.` : 'All items are Done or N/A.';
  let all = '';
  if (v.id === 'nc-3.3') { const I0 = curInst(), P = I0 ? cynetPushState(I0) : null; if (P && P.s3) all = `<button type="button" class="small" style="width:auto;margin:6px 0" data-cpush="*"${P.why ? ' disabled' : ''} title="${esc(P.why || 'Push to every machine not yet in Cynet (you confirm the list first)')}">Push to all not-yet-in-Cynet machines (${P.candidates.length})</button>`; }
  return `<div class="ck-wrap"><b class="lbl">Checklist</b><p class="sm mute ck-summary">${esc(left)}</p>${all}${mid}</div>`;
}
async function setChecklist(stepId, itemId, status) {
  const s = findStep(stepId); if (!s) throw new Error('step not found');
  const I = curInst();
  const v = I ? stepView(I, s) : null;
  const items = v ? checklistItems(v) : [];
  if (!items.some(it => it.id === itemId)) throw new Error('unknown checklist item');
  if (!['done', 'skipped', 'todo'].includes(status)) throw new Error('invalid checklist status');
  S.open['t-' + stepId] = true;
  const d = detailObj(s);
  const ch = Object.assign({}, d.checklist || {});
  if (status === 'todo') delete ch[itemId]; else ch[itemId] = status;
  d.checklist = ch;
  const what = status === 'todo' ? `checklist ${itemId} reopened` : `checklist ${itemId} → ${status === 'skipped' ? 'N/A' : 'Done'}`;
  // Completing every checklist item does not mark the step done; a person still has to click Mark done (manual steps especially).
  const patch = {detail: d};
  if (stepId === DATA_STEP && items.length) {   // status follows the checklist like the bot does: partial while some are ticked / N/A, done when all are, todo when none
    const n = items.length, k = items.filter(it => ch[it.id] === 'done' || ch[it.id] === 'skipped').length, cur = s.status || 'todo';
    const nx = k === n ? 'done' : k > 0 ? 'partial' : 'todo';
    if (cur !== nx && !['skipped', 'needs_input', 'in_progress'].includes(cur)) Object.assign(patch, {status: nx, statusBy: S.who, statusAt: nowIso()});
  }
  await patchStep(stepId, patch, what);
}

const TAG_LABEL = {BOT: 'Grokbot', 'BOT+CLIENT': 'Grokbot', CLIENT: 'Client', MANUAL: 'Team'};
const TAG_CLS = {BOT: 'owner-bot', 'BOT+CLIENT': 'owner-bot', CLIENT: 'owner-client', MANUAL: 'owner-team'};
const TAG_OPT = {BOT: 'Grokbot', 'BOT+CLIENT': 'Grokbot + client', CLIENT: 'Client', MANUAL: 'Team'};
const STATUS_LABEL = {todo: 'To do', in_progress: 'In progress', needs_input: 'Needs input', partial: 'Partially complete', done: 'Done', skipped: 'N/A'};
const STATE_PILL = {done: ['ok', 'Done'], na: ['', 'N/A'], failed: ['bad', 'Failed'], needs: ['warn', 'Needs input'], working: ['info', 'In progress'],
  queued: ['queued', 'Queued for Grokbot'], blocked: ['', 'Waiting'], ready: ['warn', 'Ready'], partial: ['partial', 'Partially complete']};
const STATUS_PILL = {'Complete': 'ok', 'Needs attention': 'bad', 'In progress': 'info', 'Not started': ''};

// Atera link state of a customer. A request made in this tool stores a marker in AteraCustomerId until the runner
// (botctl process-customer-requests) creates the customer in Atera and writes the real id back. No secret ever lives in this client.
const AT_PENDING = 'pending_atera', AT_REVIEW = 'needs_review', AT_ERROR = 'atera_error', AT_INPUT = 'needs_input', AT_CHOICE = 'needs_choice';
function ateraState(i) {
  const a = String((i && i.atera) || '').trim();
  if (!a) return null;
  if (a === AT_PENDING) return {k: 'pending', cls: 'warn', text: 'Pending Atera'};
  if (a === AT_REVIEW) return {k: 'review', cls: 'bad', text: 'Duplicate (needs review)'};
  if (a === AT_ERROR) return {k: 'error', cls: 'bad', text: 'Atera error (see notes)'};
  if (a === AT_INPUT) return {k: 'input', cls: 'warn', text: 'Needs contact'};
  if (a === AT_CHOICE) return {k: 'choice', cls: 'warn', text: 'Needs your choice'};
  return {k: 'ready', cls: 'ok', text: /^\d+$/.test(a) ? `Ready (Atera #${a})` : `Atera ${a}`};
}
const ateraBadge = i => { const s = ateraState(i); return s ? `<span class="pill ${s.cls}" data-atera="${s.k}">${esc(s.text)}</span>` : ''; };
// The Atera onboarding ticket (botctl ticket-sync) is recorded in the instance notes as 'Atera onboarding ticket: #<id> (...)'.
const ateraTicketOf = i => { const m = String((i && i.notes) || '').match(/Atera onboarding ticket:\s*#(\d+)/); return m ? m[1] : ''; };

// ---------- Atera name directory (read-only cache written by Grokbot's watcher: ids, names, domains, contact e-mails; never secrets) ----------
// Rows of the steps list with OnbInstanceId '_name-directory'. Used only to suggest "Similar existing clients" on the + New client form; the watcher
// still checks live Atera before it creates anything. A missing directory just means no suggestions.
const DIR_ID = '_name-directory';
const S_DIR = {customers: [], contacts: [], at: '', ready: false, key: '', busy: false};
async function unpackGz(b64) {
  const bin = Uint8Array.from(atob(b64), c => c.charCodeAt(0));
  const stream = new Blob([bin]).stream().pipeThrough(new DecompressionStream('gzip'));
  return JSON.parse(await new Response(stream).text());
}
async function loadDirectory() {
  const rows = (S.steps || []).filter(r => r.instanceId === DIR_ID);
  const key = rows.map(r => r.id + '|' + (r.updatedAt || '') + '|' + (r.notes || '')).sort().join(';');
  if (key === S_DIR.key || S_DIR.busy) return;
  S_DIR.busy = true;
  try {
    const head = rows.find(r => r.id === 'customers');
    if (!head) { S_DIR.customers = []; S_DIR.contacts = []; S_DIR.ready = false; S_DIR.key = key; return; }
    const hd = detailObj(head);
    S_DIR.customers = (hd.c || []).map(([id, name, domain]) => ({id, name, domain}));
    S_DIR.at = head.updatedAt || hd.at || '';
    const contacts = [];
    for (const r of rows.filter(r => /^contacts-\d+$/.test(r.id)).sort((a, b) => a.id.localeCompare(b.id, undefined, {numeric: true}))) {
      const dd = detailObj(r); let by = dd.k;
      if (!by && dd.d && typeof DecompressionStream !== 'undefined') { try { by = await unpackGz(dd.d); } catch (e) { console.warn('directory part failed', e); } }
      for (const [cust, lst] of Object.entries(by || {})) for (const [id, name, email] of lst) contacts.push({id, cust: Number(cust), name, email});
    }
    S_DIR.contacts = contacts; S_DIR.ready = true; S_DIR.key = key;
    if ($('#custDialog') && $('#custDialog').open) renderSimilar();
  } finally { S_DIR.busy = false; }
}
let S_SIM = {cchoice: '', kchoice: '', userC: false};   // the user's picks in the + New client dialog: 'existing:<id>' | 'new'
// Company / brand (Alpha CIS or Best Fit IT): the 'Company / brand' selector at the top of the client page saves its value as a note line
// 'Company / brand: <name>' on the instance (latest wins, default Alpha CIS). The selector shows exactly brandOf(I), so it decides the checklist.
// Best Fit IT clients are not billed through Alpha CIS QuickBooks: Grokbot marks their QuickBooks and billing steps N/A, and files the Atera ticket under Best Fit IT.
const BRANDS = ['Alpha CIS', 'Best Fit IT'];
function brandOf(I) {
  let last = BRANDS[0]; const re = /^[ \t]*(?:\[\d{4}-\d{2}-\d{2}T[^\]\n]*Z [^\]\n]*\][ \t]*)?Company \/ brand:[ \t]*(Alpha CIS|Best Fit IT)[ \t]*\r?$/gim;   // only a whole selector line (stamped or the import's unstamped first line), never the words inside a typed note
  let m; const notes = String((I && I.notes) || '');
  while ((m = re.exec(notes))) last = BRANDS.find(b => b.toLowerCase() === m[1].toLowerCase()) || last;
  return last;
}
const ticketBadge = i => { const t = ateraTicketOf(i); return t ? `<a class="pill ok" data-ticket="${esc(t)}" href="https://app.atera.com/#/ticket/${esc(t)}" target="_blank" rel="noopener" title="Open the Atera onboarding ticket">Ticket #${esc(t)}</a>` : ''; };
const normName = s => String(s || '').toLowerCase().replace(/[^a-z0-9 ]+/g, ' ').replace(/\b(inc|llc|ltd|llp|corp|corporation|co|company|pc|pllc|the)\b/g, ' ').split(/\s+/).filter(Boolean).join(' ');
function catStep(track, id) { const t = S.catalog.tracks[track]; return t ? t.steps.find(s => s.id === id) : null; }
function legStep(track, id) { const t = S.legacy && S.legacy.tracks && S.legacy.tracks[track]; return t ? t.steps.find(s => s.id === id) : null; }
function defOf(inst, s) { return s.custom ? null : (catStep(inst.track, s.id) || legStep(inst.track, s.id)); }

// Approval policy (NB-7): a requester on @alphacis.com or a guest in the tenant needs no approval. Anyone else keeps the old tick.
// Steps marked `hold` in the catalog (purchases, report recipients, contact creation) always keep the tick.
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
function accountAllowed(account) {
  if (!account) return {ok: false, why: 'not signed in'};
  const expected = String(CFG.tenantId || '').toLowerCase();
  const tid = String(account.tenantId || (account.idTokenClaims && account.idTokenClaims.tid) || '').toLowerCase();
  if (!expected || !tid || tid !== expected) {
    return {ok: false, why: 'This account is not in the Alpha CIS Microsoft 365 tenant.'};
  }
  const email = account.username || (account.idTokenClaims && (account.idTokenClaims.preferred_username || account.idTokenClaims.upn)) || '';
  const pol = requesterPolicy(email, account);
  if (!pol.ok) {
    return {ok: false, why: 'Only @alphacis.com accounts and guests invited to the Alpha CIS tenant can use this app.'};
  }
  return {ok: true, why: pol.why};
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
  if (v.id === 'nc-3.3' && inst && inst.track === 'new-client' && cynetManualOf(inst)) { v.manual = true; v.bot = false; v.tag = 'MANUAL'; v.manualInstall = true; }   // Grokbot never pushes for this client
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
  if (!s.custom && cynetHiddenFor(inst)) {   // Best Fit IT: the wording used after the Dec 16 Cynet removal
    if (v.id === 'nc-6.reports') Object.assign(v, JSON.parse(JSON.stringify(BFIT_REPORTS)));
    if (v.id === 'nc-4.2' && Array.isArray(v.method)) v.method = JSON.parse(JSON.stringify(BFIT_NC42_METHOD));
    if (d && d.title) v.title = (v.id === 'nc-6.reports') ? BFIT_REPORTS.title : d.title;
    for (const k of ['method', 'guide']) v[k] = noCynetLines(v[k]);
    if (RETIRED_TEXT.test(String(v.done || ''))) v.done = String(v.done).split(/(?<=\.)\s+/).filter(x => !RETIRED_TEXT.test(x)).join(' ');
  }
  return v;
}
function catalogIds(track, rows) {
  // Prefer the current catalog's guide/display order. Use the legacy 39-step order when this onboarding still has old-only step ids.
  // New Client uses the 8-stage order (NC_STAGES / guide_order), not the order of objects in catalog.json. depends is informational only.
  const t = S.catalog.tracks[track] || {};
  const neu = (t.steps || []).map(s => s.id);
  const old = (((S.legacy && S.legacy.tracks && S.legacy.tracks[track]) || {}).steps || []).map(s => s.id);
  const inst = new Set([...rows.keys()]);
  if (old.some(id => inst.has(id) && !neu.includes(id))) return old;
  const staged = (typeof NC_STAGES !== 'undefined' && track === 'new-client') ? NC_STAGES.flatMap(st => st.ids) : [];
  const explicit = (t.guide_order && t.guide_order.length) ? t.guide_order : staged;
  if (explicit.length) {
    const have = new Set(neu);
    return explicit.filter(id => have.has(id)).concat(neu.filter(id => !explicit.includes(id)));
  }
  return neu.length ? neu : old;
}
function orderedIds(inst, rows) {
  const seen = new Set(), out = [];
  catalogIds(inst.track, rows).forEach(id => { if (rows.has(id) && !seen.has(id)) { out.push(id); seen.add(id); } });
  const rest = [...rows.keys()].filter(id => !seen.has(id)).sort((a, b) => {
    const ra = rows.get(a) || {}, rb = rows.get(b) || {};
    return (ra.sort - rb.sort) || String(a).localeCompare(String(b));
  });
  return out.concat(rest);
}
function stepNum(inst, rows, sid) {
  const ids = catalogIds(inst.track, rows);
  const i = ids.indexOf(sid);
  if (i >= 0) return i + 1;
  const j = orderedIds(inst, rows).indexOf(sid);
  return j >= 0 ? j + 1 : 0;
}
function waitingOn(inst, v, rows) {
  const any = anytimeOn(inst, rows);
  const open = id => { const row = rows.get(id); if (!row) return false; if (FIN(row.status, id)) return false; if (outOfScope(inst, row) && row.botQueue !== 'running') return false; return true; };
  if (any && ANYTIME_IDS[v.id]) {   // Cynet track: only the Atera link and its own earlier Cynet step
    const w = (ANYTIME_AFTER[v.id] || []).filter(open);
    if (!ateraLinked(inst) && rows.has('nc-1.3')) w.unshift('_atera');
    return w;
  }
  const order = orderedIds(inst, rows);
  const i = order.indexOf(v.id);
  if (i <= 0) return [];
  const keep = MAIN_AFTER_ANYTIME[v.id] || [];
  return order.slice(0, i).filter(id => !(any && ANYTIME_IDS[id] && !keep.includes(id)) && open(id));
}
function waitLabel(inst, rows, waiting, v) {
  if (!waiting.length) return '';
  if (v && ANYTIME_IDS[v.id] && anytimeOn(inst, rows)) {   // runs anytime: say what it waits for, never "Waiting on step N"
    const w = waiting[waiting.length - 1];
    return 'Waits only for ' + (w === '_atera' ? 'the Atera customer link' : (ANYTIME_WAIT_FOR[w] || 'the earlier Cynet step'));
  }
  // Nearest unfinished earlier step (the immediate predecessor), not the first incomplete step in the whole guide.
  // So nc-3.agents (after the Cynet push) waits on nc-3.3, not on an earlier Cynet step like nc-3.1.
  const id = waiting[waiting.length - 1];
  const n = stepNum(inst, rows, id);
  return 'Waiting on step ' + n + ': ' + stepTitle(inst, id);
}
function outOfScope(inst, v) {
  if (!inst || inst.track !== 'new-client' || !SVC_OF[v.id]) return false;
  const p = profileOf(inst);
  if (!p.confirmed) return false;
  return !inScope(p, v.id);
}
function stateOf(inst, v, rows) {
  const waiting = waitingOn(inst, v, rows);
  let state;
  if (v.status === 'done') state = 'done';
  else if (v.status === 'skipped' || (outOfScope(inst, v) && v.botQueue !== 'running')) state = 'na';
  else if (v.status === 'partial') state = 'partial';
  else if (waiting.length) {
    if (v.status === 'in_progress' || v.botQueue === 'running') state = 'working';
    else state = 'blocked';
  }
  else if (v.botQueue === 'failed') state = 'failed';
  else if (v.status === 'needs_input') state = 'needs';
  else if (v.status === 'in_progress' || v.botQueue === 'running') state = 'working';
  else if (v.botQueue === 'paused') state = 'paused';
  else if (v.botQueue === 'queued') state = 'queued';
  else state = 'ready';
  return {state, waiting};
}
const instSteps = id => { const off = cynetHiddenFor(S.instances.find(i => i.id === id)); return S.steps.filter(s => s.instanceId === id && !(off && CYNET_STEPS.has(s.id))).sort((a, b) => a.sort - b.sort || String(a.id).localeCompare(String(b.id))); };
const curInst = () => S.instances.find(i => i.id === S.cur);
function buildSteps(I) {
  const rows = instSteps(I.id), map = new Map(rows.map(s => [s.id, s]));
  const out = rows.map(s => { const v = stepView(I, s); return Object.assign(v, stateOf(I, v, map), {stepN: stepNum(I, map, s.id), anytime: !!(ANYTIME_IDS[s.id] && anytimeOn(I, map))}); });
  const byId = new Map(out.map(v => [v.id, v]));
  const first = orderedIds(I, map).map(id => byId.get(id)).find(v => v && !v.anytime && v.state !== 'done' && v.state !== 'na' && !isAgentPartial(v.id, v.state));
  const current = first && first.state !== 'blocked' ? first : null;   // the Cynet track is not "the" current step; a step held by nc-3.1 is not runnable yet
  out.forEach(v => {
    v.current = !!(current && current.id === v.id);
    v.act = v.current || (v.anytime && v.state !== 'blocked');   // may be run / ticked now: the current step, or a Cynet-track step that is not waiting on its own prerequisite
    v.defOpen = ['failed', 'needs', 'working', 'partial'].includes(v.state) || (current && current.id === v.id) || (v.anytime && v.act && v.state !== 'done' && v.state !== 'na');
  });
  return out;
}
function progress(steps) {
  const c = {}; STATUSES.forEach(x => c[x] = 0); const q = {}; QSTATES.forEach(x => q[x] = 0);
  steps.forEach(s => { c[s.status] = (c[s.status] || 0) + 1; if (s.botQueue) q[s.botQueue] = (q[s.botQueue] || 0) + 1; });
  const total = steps.length, applicable = total - (c.skipped || 0), done = c.done || 0, partial = c.partial || 0;
  // Per accomplishment (Allen, Dec 16 2026, 5:19 PM ET): every checklist line is one accomplishment, a step without a checklist is one,
  // and N/A is left out (an N/A step, and an N/A checklist line). A partial step counts by its ticked lines, not as half a step.
  // A done step counts all its lines as done (the guide and botctl refuse 'done' while a line is open). A partial step with no checklist
  // (an agent check) is not done yet, so it counts 0 of 1. total/applicable/done/partial/na above stay step counts (client status uses them).
  const A = accomplishments(steps);
  return {total, applicable, done, partial, na: c.skipped || 0, percent: A.applicable ? Math.round(100 * A.done / A.applicable) : 0, c, q, acc: A};
}
function accomplishments(steps) {
  let total = 0, na = 0, done = 0;
  for (const s of steps) {
    const st = s.status || 'todo', items = checklistItems(s);
    if (!items.length) { if (st === 'skipped') { na++; continue; } total++; if (st === 'done') done++; continue; }
    if (st === 'skipped') { na += items.length; continue; }   // N/A step: its lines are out too
    const cs = checklistState(s);
    for (const it of items) {
      if (cs[it.id] === 'skipped') { na++; continue; }
      total++;
      if (st === 'done' || cs[it.id] === 'done') done++;
    }
  }
  return {total: total + na, applicable: total, done, na};
}
function custStatus(P, steps) {
  if (P.applicable && P.done === P.applicable) return 'Complete';
  if (steps.some(s => s.state === 'failed' || s.state === 'needs')) return 'Needs attention';
  if (P.done > 0 || P.partial > 0 || steps.some(s => s.state === 'working' || s.state === 'queued' || s.state === 'partial')) return 'In progress';
  return 'Not started';
}
const nextStep = steps => steps.find(s => s.current) || steps.find(s => ['failed', 'needs', 'working', 'queued', 'ready'].includes(s.state));
const bar = (p, big) => `<div class="bar ${big ? 'big' : ''} ${p === 100 ? 'complete' : ''}" role="progressbar" aria-valuenow="${p}" aria-valuemin="0" aria-valuemax="100"><i style="width:${p}%"></i></div>`;
const ownerPills = v => `<span class="pill ${TAG_CLS[v.tag] || 'owner-team'}">${TAG_LABEL[v.tag] || 'Team'}</span>${v.withClient && v.tag !== 'CLIENT' ? ' <span class="pill owner-client">+ client</span>' : ''}`;
const queueable = steps => steps.filter(s => s.bot && (s.current || (s.act && !AGENT_PARTIAL_IDS[s.id] && s.id !== DATA_STEP)) && ['ready', 'failed'].includes(s.state));   // nc-3.agents is a watcher-only check, never queued


// =====================================================================================================
// v3 UI: tracker layout (board with stage tracker per client -> client page with "Next up", Customer &
// agreement box and one card per stage). Everything above this line (SharePoint store, sign-in, policy,
// step logic) is unchanged from v2, so Grokbot (bot/botctl.py) keeps working on the same lists and rows.
// =====================================================================================================

// ---------- stages: the 24 New Client catalog steps grouped into 8 stages ----------
const NC_STAGES = [
  {id: 'intake', title: 'Intake', blurb: 'Confirm the client details, then send the first three emails by hand.',
    note: 'Team sends these emails from their own mailbox. Grokbot never drafts or sends client email.', ids: ['nc-1.1', 'nc-1.2', 'nc-4.access']},
  {id: 'accounts', title: 'Accounts', blurb: 'QuickBooks customer, Atera customer, install link, and the IT Information Document filed in Atera.',
    note: 'Grokbot checks for duplicates first and stops on a match. Passwords are only ever typed by a person.', ids: ['nc-2.1', 'nc-1.3', 'nc-1.4', 'nc-3.handoff', 'nc-3.6', 'nc-3.data']},
  {id: 'billing', title: 'Billing', blurb: 'First invoice saved as a draft for you to send, then the recurring invoice.',
    note: 'Invoices are saved as drafts and never sent by Grokbot. Recurring invoicing is set up as a normal Grokbot step (monthly on the 20th, auto-send).', ids: ['nc-2.invoice', 'nc-2.5']},
  {id: 'rollout', title: 'Agent rollout', blurb: 'Send the install link, then Grokbot counts Atera check-ins. One verified Atera agent is enough to continue; the step stays partially complete until every expected endpoint is in Atera.', ids: ['nc-4.1', 'nc-4.2', 'nc-4.robin', 'nc-4.12']},
  {id: 'cynet', title: 'Cynet security', blurb: 'Cynet group with the exact Atera name, Microsoft 365 integration, the agent pushed through Atera, then a Cynet check-in count. The group, the push and the check-in run anytime (they do not wait for earlier steps and nothing waits for them); the Microsoft 365 integration keeps its place in the guide order. One Cynet agent is enough to continue; the step stays partially complete until every expected endpoint is in the Cynet group.', ids: ['nc-3.1', 'nc-3.2', 'nc-3.3', 'nc-3.agents']},
  {id: 'assess', title: 'Assessment', blurb: 'Inventory, network scan and Wi-Fi survey, then the Client Overview, recommendations and network map.', ids: ['nc-4.inventory', 'nc-4.network', 'nc-4.docs']},
  {id: 'migration', title: 'Migration', blurb: 'Pick the equipment for each service. The email to the old provider fills in from the runbook.',
    note: 'Mostly vendor and client actions. Each one can be marked N/A.', ids: ['nc-5.1', 'nc-5.2', 'nc-5.3', 'nc-5.voip']},
  {id: 'reports', title: 'Reporting', blurb: 'Monthly Atera and Cynet reports to the primary contact.', ids: ['nc-6.reports']}
];
// Steps that only apply when a service is in the agreement ('provider' = there is an outgoing IT provider).
const SVC_OF = {'nc-1.2': ['provider'], 'nc-3.1': ['cynet'], 'nc-3.2': ['cynet', 'm365'], 'nc-3.3': ['cynet'], 'nc-3.agents': ['cynet'], 'nc-5.1': ['firewall'], 'nc-5.2': ['ubiquiti'], 'nc-5.3': ['m365'], 'nc-5.voip': ['voip']};
const SERVICES = [['atera', 'Workstations & servers (Atera)'], ['cynet', 'Cynet security'], ['m365', 'Microsoft 365'], ['firewall', 'Firewall'], ['ubiquiti', 'Ubiquiti network / Wi-Fi'], ['voip', 'VoIP phones'], ['backup', 'Backup']];
const AUTO_SKIP = "[auto] Not in this client's agreement", AUTO_BACK = '[auto] Back in the agreement';
const AUTO_RUN_RE = /Auto-run Grokbot steps:\s*(on|off)\b/gi;
function autoRunOf(I) {
  let last = 'on';
  const re = new RegExp(AUTO_RUN_RE.source, 'gi');
  let m; const notes = String((I && I.notes) || '');
  while ((m = re.exec(notes))) last = m[1].toLowerCase();
  return last !== 'off';
}


// ---------- runbook: what to ask the old provider for, by equipment ----------
const RUNBOOK = {
  'nc-5.1': {k: 'fw', what: 'Firewall', ask: 'firewall', label: 'Equipment', opts: {
    'SonicWall': ['Transfer the device registration in MySonicWall to info@alphacis.com (Product Management > Transfer).', 'Send the admin username and password through a secure link, not plain email.', 'Export the current configuration (.exp) and send it to us.', 'Tell us the support and license expiry dates (Capture ATP, Gateway Security).', 'Remove your remote management access (GMS / NSM) once we confirm we have control.'],
    'Fortinet FortiGate': ['Transfer the FortiCare registration to info@alphacis.com.', 'Send the admin credentials through a secure link.', 'Send a full configuration backup.', 'Unlink the device from your FortiCloud account.', 'Tell us the FortiGuard license expiry date.'],
    'Cisco Meraki MX': ['Add info@alphacis.com as a full organization admin in the Meraki dashboard.', 'Tell us the license co-term expiry date.', 'Remove your own admin accounts once we confirm access.'],
    'Other / unknown': ['Send the make, model and serial number of the firewall.', 'Send admin credentials through a secure link.', 'Send a configuration backup and any license details.']}},
  'nc-5.2': {k: 'ubnt', what: 'Ubiquiti network', ask: 'Ubiquiti network', label: 'Equipment', opts: {
    'UniFi Cloud Gateway / Dream Machine': ['Transfer site ownership in unifi.ui.com to info@alphacis.com (Settings > Admins > Transfer Ownership).', 'Send the local admin credentials through a secure link.', 'Send a recent backup (.unf) of the console.', 'Remove your admin accounts after the transfer.'],
    'Self-hosted UniFi controller': ['Tell us where the controller runs (server name or cloud host).', 'Export a site backup (.unf) and send it to us.', 'Send controller and device SSH credentials through a secure link.'],
    'UniFi Site Manager (cloud)': ['Invite info@alphacis.com as Super Admin on the site.', 'Transfer site ownership once we accept.', 'Remove your admin accounts after the transfer.']}},
  'nc-5.3': {k: 'sher', what: 'Microsoft 365 licenses', ask: 'Microsoft 365 licensing', label: 'Where the licenses come from now', opts: {
    'Through another Microsoft partner (CSP)': ['Send the list of subscriptions, license counts and renewal dates.', 'Do not renew the subscriptions at the end of their term; we will move them to our Sherweb account.', 'Remove your partner relationship (GDAP/DAP) from the tenant after the move.'],
    'Bought directly from Microsoft': ['No action is needed from you. We will buy matching licenses through Sherweb and cancel the direct ones at renewal.'],
    'Through GoDaddy': ['Send the GoDaddy account owner contact.', 'We will schedule the GoDaddy defederation with the client, since GoDaddy controls the tenant.']}},
  'nc-5.voip': {k: 'voip', what: 'VoIP phones', ask: 'phone service', label: 'Current phone provider', opts: {
    'RingCentral': ['Send the account number and the porting PIN.', 'Send a recent bill showing the service address.', 'Send the list of phone numbers, extensions and the call flow (IVR) setup.'],
    '8x8': ['Send the account number and a recent bill.', 'Send the list of numbers and the auto attendant setup.', 'Sign the Letter of Authorization we will send.'],
    'Vonage': ['Send the account number, account PIN and a recent bill.', 'Send the list of numbers and the call flow setup.'],
    'Other hosted VoIP': ['Send the provider name, account number and porting PIN.', 'Send a recent bill and the list of numbers.', 'Send the call flow (IVR) setup.']}}
};

// ---------- client profile: kept as a "Customer details" note on the onboarding (Grokbot reads instance notes) ----------
const PROFILE_HEAD = 'Customer details';
const PKEYS = [['contact', 'Primary contact'], ['email', 'Primary contact email'], ['phone', 'Main phone'], ['address', 'Site address'], ['type', 'Contract'],
  ['users', 'Users supported'], ['machines', 'Machines supported'], ['fee', 'Monthly fee'], ['onb', 'Onboarding fee'], ['start', 'Start date'], ['term', 'Term'],
  ['prov', 'Outgoing IT provider'], ['provContact', 'Provider contact'], ['provEmail', 'Provider email'], ['services', 'Services'],
  ['eq_fw', 'Firewall equipment'], ['eq_ubnt', 'Ubiquiti setup'], ['eq_sher', 'Microsoft licenses bought'], ['eq_voip', 'Phone provider']];
const TYPES = ['Monitoring Only', 'Unlimited', 'Security + Unlimited'];
const first = n => String(n || '').replace(/^Dr\.?\s+/, '').split(' ')[0];
const money = n => '$' + Number(n || 0).toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2});
const svcList = p => String(p.services || '').split(/\s*;\s*/).map(l => (SERVICES.find(s => s[1] === l || s[0] === l) || [])[0]).filter(Boolean);
function profileOf(I) {
  const p = {confirmed: false, type: 'Unlimited', services: 'Workstations & servers (Atera); Cynet security; Microsoft 365'};
  let at = null;   // 'Main contact from Atera' note (written by the hourly check, NB-44): fills only a blank contact, never overrides one a person gave
  for (const n of parseNotes(I.notes)) {
    const lines = n.text.split('\n');
    if (lines[0].startsWith('Main contact from Atera')) { for (const l of lines) { const m = l.match(/^Contact:\s*(.*?)\s*(?:<([^>]+)>)?\s*$/); if (m) at = {name: m[1], email: m[2] || ''}; } continue; }
    if (lines[0].startsWith('New customer request')) {
      for (const l of lines) { const m = l.match(/^Contact:\s*(.*?)\s*(?:<([^>]+)>)?$/); if (m) { if (m[1] && !p.contact) p.contact = m[1]; if (m[2] && !p.email) p.email = m[2]; }
        const mm = l.match(/^Machines supported:\s*(\d+)\s*$/); if (mm && !p.machines) p.machines = mm[1]; }
    }
    if (lines[0].startsWith(PROFILE_HEAD)) {
      Object.assign(p, {confirmed: true, by: n.who, at: n.ts});
      for (const k of PKEYS) delete p[k[0]];
      for (const l of lines.slice(1)) { const m = l.match(/^([^:]+):\s*(.*)$/); const k = m && PKEYS.find(x => x[1] === m[1].trim()); if (k) p[k[0]] = m[2].trim().replace(/^\$/, '').replace(/,/g, k[0] === 'fee' || k[0] === 'onb' ? '' : ','); }
      if (!p.services) p.services = '';
    }
  }
  if (at) { if (!p.contact && at.name) { p.contact = at.name; p.contactFromAtera = true; } if (!p.email && at.email) { p.email = at.email; p.contactFromAtera = true; } }
  return p;
}
function profileText(p) {
  const v = Object.assign({}, p);
  return [`${PROFILE_HEAD} (from the contract; the latest block replaces earlier ones)`]
    .concat(PKEYS.filter(([k]) => String(v[k] ?? '').trim()).map(([k, l]) => `${l}: ${oneLine(v[k])}`)).join('\n');
}
const rank = p => p.type === 'Monitoring Only' ? 'NONE' : Number(p.fee) > 1000 ? 'GOLD' : 'SILVER';
function bill(p) {
  if (!p.start || !p.fee) return null; const d = new Date(p.start + 'T00:00:00'); if (isNaN(d)) return null;
  const dim = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate(), day = d.getDate(), days = dim - day + 1, fee = Number(p.fee);
  const pr = day === 1 ? fee : Math.round(fee * days / dim * 100) / 100;
  const r = day < 20 ? new Date(d.getFullYear(), d.getMonth(), 20) : new Date(d.getFullYear(), d.getMonth() + 1, 20), end = new Date(d.getFullYear(), d.getMonth(), dim);
  const f = x => x.toLocaleDateString([], {month: 'short', day: 'numeric', year: 'numeric'});
  return {days, dim, pr, total: pr + Number(p.onb || 0), from: f(d), to: f(end), rec: f(r)};
}
const inScope = (p, id) => (SVC_OF[id] || []).every(s => s === 'provider' ? !!String(p.prov || '').trim() : svcList(p).includes(s));

// ---------- per-client view model ----------
function stagesOf(I, steps) {
  let out;
  const STAGES = cynetHiddenFor(I) ? NC_STAGES.map(st => st.id === 'reports' ? Object.assign({}, st, {blurb: 'Monthly Atera reports to the primary contact.'}) : st) : NC_STAGES;
  if (I.track === 'new-client') {
    // Fill each stage from catalog guide_order between this stage's first id and the next stage's first id,
    // so a new catalog step (e.g. nc-3.agents after nc-3.3) shows in the right stage even if NC_STAGES.ids is stale.
    const have = new Set(steps.map(s => s.id));
    const order = catalogIds(I.track, new Map(steps.map(s => [s.id, s])));
    const used = new Set();
    out = STAGES.map((st, i) => {
      const next = STAGES[i + 1];
      const start = order.indexOf(st.ids[0]);
      const end = next ? order.indexOf(next.ids[0]) : order.length;
      const ids = (start >= 0 ? order.slice(start, end >= 0 ? end : order.length) : st.ids).filter(id => have.has(id));
      const ss = ids.map(id => steps.find(s => s.id === id)).filter(Boolean);
      ss.forEach(s => used.add(s.id));
      return Object.assign({}, st, {steps: ss});
    });
    const rest = steps.filter(s => !used.has(s.id));
    if (rest.length) out.push({id: 'other', title: 'Other steps', blurb: 'Custom steps added for this client.', steps: rest});
  } else {
    const T = S.catalog.tracks[I.track]; out = [];
    steps.forEach(s => { let x = out.find(z => z.title === s.section); if (!x) out.push(x = {id: 'sec-' + slug(s.section || 'steps'), title: s.section || 'Steps', blurb: '', note: T && T.section_notes && T.section_notes[s.section], steps: []}); x.steps.push(s); });
  }
  return out.filter(s => s.steps.length).map((s, i) => Object.assign(s, {n: i + 1}));
}
const FINS = (st, id) => st === 'done' || st === 'na' || isAgentPartial(id, st);
function stageState(st) {
  const v = st.steps;
  if (v.every(s => s.state === 'na')) return 'skip';
  if (v.every(s => FINS(s.state, s.id))) return 'done';
  if (v.some(s => s.state === 'failed' || s.state === 'needs')) return 'failed';
  if (v.some(s => ['ready', 'working', 'queued', 'done', 'partial'].includes(s.state))) return 'active';
  return 'locked';
}
function model(I) {
  const steps = buildSteps(I), stages = stagesOf(I, steps), P = progress(steps), prof = profileOf(I);
  const needDetails = I.track === 'new-client' && !prof.confirmed;
  let status = custStatus(P, steps);
  if (steps.some(s => s.state === 'queued' || s.state === 'working') && status === 'In progress') status = 'With Grokbot';
  if (needDetails && status !== 'Needs attention') status = steps.length ? 'Waiting on details' : 'Not started';
  const next = steps.find(s => s.current) || stages.flatMap(s => s.steps).find(s => s.state === 'failed' || s.state === 'needs' || s.state === 'ready' || s.state === 'working' || s.state === 'queued');
  const cur = next ? stages.find(s => s.steps.includes(next)) : stages.find(s => !['done', 'skip'].includes(stageState(s)));
  return {I, steps, stages, P, prof, needDetails, status, next, cur};
}
const STATUS_CLS = {'Complete': 'p-ok', 'Needs attention': 'p-bad', 'In progress': 'p-blue', 'With Grokbot': 'p-bot', 'Waiting on details': 'p-warn', 'Not started': ''};
const STEP_CLS = {done: 'done', na: 'na', failed: 'failed', needs: 'failed', working: 'queued', queued: 'queued', paused: 'na', blocked: 'blocked', ready: 'ready', partial: 'partial'};
const owner = v => v.bot ? `<span class="pill p-bot">Grokbot${v.withClient ? ' + client' : ''}</span>` : `<span class="pill">${v.tag === 'CLIENT' ? 'Client' : 'Team'}</span>`;
const stepTitle = (I, id) => ((catStep(I.track, id) || legStep(I.track, id) || {}).title || id).split(' (')[0];
const firstUrl = t => (String(t || '').match(/https?:\/\/[^\s<>"')\]]+/) || [])[0] || '';
const installLink = M => { const s = M.steps.find(x => x.id === 'nc-1.4'); return s ? firstUrl(s.botResult) || firstUrl(s.notes) : ''; };
function rolloutCounts(v) {
  const t = String((v && v.botResult) || '');
  const a = t.match(/Atera\s+(\d+|unknown)\s*\/\s*(\d+)/i);
  const c = t.match(/Cynet\s+(\d+|unknown)\s*\/\s*(\d+)/i);
  return {atera: a ? a[1] : null, cynet: c ? c[1] : null, n: (a && a[2]) || (c && c[2]) || null};
}
function fmtSeen(t) {
  if (!t) return '';
  const d = new Date(t);
  return Number.isNaN(d.getTime()) ? String(t) : fmt(t);
}
function machinesFrom(s) {
  const d = detailObj(s);
  if (!d || !Array.isArray(d.machines)) return null;
  return {machines: d.machines, checked_at: d.checked_at || null};
}
function instMachines(M, v) {
  const mine = v ? machinesFrom(v) : null;
  if (mine && mine.machines.length) return mine;
  if (v && v.id === 'nc-3.3' && M && M.steps) {
    for (const sid of ['nc-4.2', 'nc-3.agents']) {
      const s = M.steps.find(x => x.id === sid);
      const got = s && machinesFrom(s);
      if (got && got.machines.length) return got;
    }
  }
  return mine;
}
function ynPill(v) {
  if (v === true) return '<span class="pill ok">Yes</span>';
  if (v === false) return '<span class="pill">No</span>';
  return '<span class="mute">—</span>';
}
function latestCheckedAt(M) {
  let best = '';
  if (!M || !M.steps) return best;
  for (const sid of Object.keys(AGENT_PARTIAL_IDS)) {
    const got = machinesFrom(M.steps.find(x => x.id === sid) || {});
    const ts = got && got.checked_at;
    if (ts && (!best || String(ts) > String(best))) best = ts;
  }
  return best;
}
function cpBtn(M, v, m) {   // per-device Push on the machines table (Cynet steps only)
  if (!v || !(v.id === 'nc-3.3' || v.id === 'nc-3.agents') || !M || !M.I || M.I.track !== 'new-client' || m.atera !== true || m.cynet === true) return '';
  const P = cynetPushState(M.I), can = P.candidates.some(c => c.machine === m.machine);
  return `<button type="button" class="small" data-cpush="${esc(m.machine || '')}"${P.why || !can ? ' disabled' : ''} title="${esc(P.why || (can ? 'Push Cynet to ' + m.machine + ' through Atera (you confirm first)' : 'Already ticked Done / N/A'))}">Push</button>`;
}
function machinesHtmlNoCynet(M, v) {   // Best Fit IT: the Atera-only machines table from the Dec 16 removal
  const got = instMachines(M, v);
  const list = (got && got.machines) || [];
  const p = (M && M.prof) || {};
  const counts = rolloutCounts(v);
  const aFromList = list.filter(m => m.atera === true).length;
  const aN = list.length ? aFromList : (counts.atera != null && counts.atera !== 'unknown' ? Number(counts.atera) : null);
  const den = p.machines || counts.n || (list.length ? String(list.length) : '');
  const missA = list.filter(m => m.missing === 'atera').length;
  const bits = [];
  if (aN != null && den !== '') bits.push('Atera ' + aN + '/' + den);
  else if (aN != null) bits.push('Atera ' + aN);
  if (missA) bits.push(missA + ' missing Atera');
  const when = got && got.checked_at ? `<span class="when">Checked ${esc(fmtSeen(got.checked_at))}</span>` : '';
  const canRefresh = v && AGENT_PARTIAL_IDS[v.id];
  const checking = !!(canRefresh && S.refreshing && M && M.I && S.refreshing.id === M.I.id);
  const btn = canRefresh ? `<button type="button" class="small" data-mrefresh="${esc(v.id)}"${checking ? ' disabled' : ''}>${checking ? 'Checking…' : 'Refresh'}</button>` : '';
  const head = (bits.length || when || btn) ? `<div class="mach-head">${(bits.length || when) ? `<div class="mach-sum">${esc(bits.join(' · '))}${when ? (bits.length ? ' · ' : '') + when : ''}</div>` : '<div class="mach-sum"></div>'}${btn}</div>` : '';
  if (!list.length) {
    if (!den && aN == null) return canRefresh ? `<div class="mach">${head}</div>` : '';
    return `<div class="mach">${head}<div class="kv"><div><span>Expected machines</span>${esc(den || '-')}</div>${aN != null ? `<div><span>Atera</span>${esc(aN + '/' + (den || ''))}</div>` : ''}</div></div>`;
  }
  const rows = list.map(m => {
    const flag = (m.missing === 'atera' && m.atera !== true) ? 'not in Atera' : '';
    const on = m.online === true ? 'Online' : (m.online === false ? 'Offline' : '—');
    return `<tr${flag ? ' class="miss"' : ''}><td class="name">${esc(m.machine || '')}</td><td>${ynPill(m.atera)}</td><td>${esc(on)}</td><td>${esc(fmtSeen(m.last_seen) || '—')}</td><td>${flag ? `<span class="pill warn">${esc(flag)}</span> ` : ''}</td></tr>`;
  }).join('');
  return `<div class="mach">${head}<div class="mach-scroll"><table class="mini mach-tbl"><thead><tr><th>Machine</th><th>Atera</th><th>Online</th><th>Last seen</th><th></th></tr></thead><tbody>${rows}</tbody></table></div></div>`;
}
function machinesHtml(M, v) {
  if (cynetHiddenFor(M && M.I)) return machinesHtmlNoCynet(M, v);
  const got = instMachines(M, v);
  const list = (got && got.machines) || [];
  const p = (M && M.prof) || {};
  const counts = rolloutCounts(v);
  const aFromList = list.filter(m => m.atera === true).length;
  const cFromList = list.filter(m => m.cynet === true).length;
  const aN = list.length ? aFromList : (counts.atera != null && counts.atera !== 'unknown' ? Number(counts.atera) : null);
  const cN = list.length ? cFromList : (counts.cynet != null && counts.cynet !== 'unknown' ? Number(counts.cynet) : null);
  const den = p.machines || counts.n || (list.length ? String(list.length) : '');
  const missC = list.filter(m => m.missing === 'cynet').length;
  const missA = list.filter(m => m.missing === 'atera').length;
  const bits = [];
  if (aN != null && den !== '') bits.push('Atera ' + aN + '/' + den);
  else if (aN != null) bits.push('Atera ' + aN);
  if (cN != null && den !== '') bits.push('Cynet ' + cN + '/' + den);
  else if (cN != null) bits.push('Cynet ' + cN);
  if (missC) bits.push(missC + ' missing Cynet');
  if (missA) bits.push(missA + ' missing Atera');
  const when = got && got.checked_at ? `<span class="when">Checked ${esc(fmtSeen(got.checked_at))}</span>` : '';
  const canRefresh = v && AGENT_PARTIAL_IDS[v.id];
  const checking = !!(canRefresh && S.refreshing && M && M.I && S.refreshing.id === M.I.id);
  const btn = canRefresh ? `<button type="button" class="small" data-mrefresh="${esc(v.id)}"${checking ? ' disabled' : ''}>${checking ? 'Checking…' : 'Refresh'}</button>` : '';
  const head = (bits.length || when || btn) ? `<div class="mach-head">${(bits.length || when) ? `<div class="mach-sum">${esc(bits.join(' · '))}${when ? (bits.length ? ' · ' : '') + when : ''}</div>` : '<div class="mach-sum"></div>'}${btn}</div>` : '';
  if (!list.length) {
    if (!den && aN == null && cN == null) return canRefresh ? `<div class="mach">${head}</div>` : '';
    return `<div class="mach">${head}<div class="kv"><div><span>Expected machines</span>${esc(den || '-')}</div>${aN != null ? `<div><span>Atera</span>${esc(aN + '/' + (den || ''))}</div>` : ''}${cN != null ? `<div><span>Cynet</span>${esc(cN + '/' + (den || ''))}</div>` : ''}</div></div>`;
  }
  const rows = list.map(m => {
    const flag = m.missing === 'cynet' ? 'missing Cynet' : (m.missing === 'atera' ? 'missing Atera' : '');
    const on = m.online === true ? 'Online' : (m.online === false ? 'Offline' : '—');
    return `<tr${flag ? ' class="miss"' : ''}><td class="name">${esc(m.machine || '')}</td><td>${ynPill(m.atera)}</td><td>${ynPill(m.cynet)}</td><td>${esc(on)}</td><td>${esc(fmtSeen(m.last_seen) || '—')}</td><td>${flag ? `<span class="pill warn">${esc(flag)}</span> ` : ''}${cpBtn(M, v, m)}</td></tr>`;
  }).join('');
  return `<div class="mach">${head}<div class="mach-scroll"><table class="mini mach-tbl"><thead><tr><th>Machine</th><th>Atera</th><th>Cynet</th><th>Online</th><th>Last seen</th><th></th></tr></thead><tbody>${rows}</tbody></table></div></div>`;
}

// ---------- data refresh ----------
function routeId() { const h = decodeURIComponent(location.hash.slice(1)); return (h && h !== '/') ? h : null; }
async function refresh(force) {
  if (S.busy && !force) return;
  try {
    S.cur = routeId();
    const d = await S.store.load(S.cur);
    S.instances = d.instances; S.steps = d.steps; S.events = d.events;
    if (S.cur && !S.instances.some(i => i.id === S.cur)) S.cur = null;
    const I = curInst();
    if (I && I.track === 'new-client' && !S.syncingScope) {
      S.syncingScope = true;
      try {
        if (await syncAgreement(I)) {
          const d2 = await S.store.load(S.cur);
          S.instances = d2.instances; S.steps = d2.steps; S.events = d2.events;
        }
      } finally { S.syncingScope = false; }
    }
    render();
    setSync((MOCK ? 'test mode · ' : 'synced ') + new Date().toLocaleTimeString([], {hour: 'numeric', minute: '2-digit', second: '2-digit'}));
  } catch (e) {
    console.error(e); setSync('offline – retrying');
    if (e.status === 403) banner('SharePoint said "access denied". Ask an admin to grant you access to the onboarding site.', true);
  }
}
function render() {
  loadDirectory().catch(e => console.warn('directory', e));
  const a = document.activeElement;
  if (a && a.dataset && a.dataset.dirty) return;                          // someone is typing a note
  if (a && a.closest && a.closest('#setupf')) return;                     // someone is editing the client details
  const y = scrollY;
  $('#view').innerHTML = S.cur && curInst() ? pageHtml(model(curInst())) : boardHtml();
  scrollTo(0, y);
}

// ---------- board ----------
function trackerHtml(M, big) {
  const cols = `style="grid-template-columns:repeat(${M.stages.length || 1},minmax(0,1fr))"`;
  return `<div class="track${big ? ' big' : ''}" ${cols}>${M.stages.map(s => {
    const v = stageState(s), c = v === 'locked' ? '' : v;
    return big ? `<a href="#" data-jump="st-${s.id}" class="${c}"><span></span><b>${s.n}. ${esc(s.title)}</b></a>` : `<i class="${c}" title="${s.n}. ${esc(s.title)}">${s.n}</i>`;
  }).join('') || '<i title="No steps yet">–</i>'}</div>`;
}
function boardHtml() {
  const L = S.instances.filter(i => S.showArch || !i.archived).sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt))).map(model);
  const n = st => L.filter(M => M.status === st).length, queued = L.reduce((k, M) => k + M.steps.filter(s => s.state === 'queued' || s.state === 'working').length, 0);
  return `<div class="topline"><div><h1>Client onboarding</h1><div class="stats">
      <div><b>${L.filter(M => M.P.percent < 100 || !M.steps.length).length}</b><span>in progress</span></div>
      <div><b>${n('Complete')}</b><span>complete</span></div>
      <div><b>${queued}</b><span>steps with Grokbot</span></div>
      <div><b>${n('Needs attention')}</b><span>need attention</span></div></div></div>
    <div class="acts"><button class="pri" data-act="newcust">+ New client</button><button data-act="other">Other onboarding</button></div></div>
  ${L.length ? `<div class="scroll"><table><thead><tr><th>Client</th><th>Status</th><th style="width:32%">Stages</th><th class="r">Done</th><th class="hide-sm">Next</th></tr></thead><tbody>
    ${L.map(M => { const T = S.catalog.tracks[M.I.track];
      return `<tr class="row" data-open="${esc(M.I.id)}" tabindex="0"><td><div class="name">${esc(M.I.name)}${M.I.archived ? ' <span class="mute sm">(archived)</span>' : ''}</div>
        <div class="sm mute">${M.I.track === 'new-client' ? `MSP [${esc(M.prof.type)}] · ${rank(M.prof)}${M.prof.start ? ' · starts ' + esc(M.prof.start) : ''}` : esc(T ? T.title : M.I.track)}</div>${ateraBadge(M.I) ? `<div style="margin-top:3px">${ateraBadge(M.I)}</div>` : ''}</td>
        <td><span class="pill ${STATUS_CLS[M.status] || ''}">${esc(M.status)}</span></td><td>${trackerHtml(M)}</td><td class="pct">${M.P.percent}%</td>
        <td class="hide-sm sm">${M.needDetails ? 'Fill in the client details' : M.next ? esc(M.next.title) : M.steps.length ? '-' : 'Onboarding not started'}</td></tr>`; }).join('')}
  </tbody></table></div>` : `<div class="card pad"><h2>No clients yet</h2><p class="mute">Click <b>+ New client</b>. Grokbot creates the Atera customer, and this page lays out every step from the welcome email to the monthly reports.</p></div>`}
  <p class="note"><a href="#/" data-act="arch">${S.showArch ? 'Hide archived clients' : 'Show archived clients'}</a> · Everyone signed in sees the same list. It refreshes by itself every ${Math.max(30, Math.min(60, CFG.refreshSeconds || 45))} seconds.</p>`;
}

// ---------- client page ----------
const handoffWait = I => 'Waiting for the client to reply with subject: IT Information Document - ' + (I && I.name ? I.name : '[CLIENT NAME]');
function nextHtml(M) {
  if (M.steps.length && M.P.applicable && M.P.done === M.P.applicable) return '<div class="next ok"><b>All steps done. Onboarding complete.</b></div>';
  if (M.needDetails) return `<div class="next"><span><b>Next up</b><br>Fill in the client details from the signed contract and click Confirm details. The emails, invoice amounts and Grokbot's instructions fill in from them.</span><a href="#" class="btn small" data-jump="setup">Go to details</a></div>`;
  const s = M.next; if (!s) return '';
  const st = M.stages.find(x => x.steps.includes(s));
  const bad = s.state === 'failed' || s.state === 'needs';
  const auto = autoRunOf(M.I);
  const what = s.state === 'failed' ? 'Grokbot could not finish: ' : s.state === 'needs' ? 'Needs input: ' : s.state === 'queued' ? 'Waiting for Grokbot to pick up: ' : s.state === 'working' ? 'Grokbot is working on: ' : s.state === 'paused' ? 'Paused: ' : (s.bot && auto && s.state === 'ready') ? 'Grokbot will start this automatically: ' : s.bot ? 'Ready for Grokbot: ' : '';
  const run = s.bot && ['ready', 'failed', 'needs'].includes(s.state) && !s.gate ? `<button class="btn small" data-q="one" data-step="${esc(s.id)}">Run now</button>` : '';
  const extra = (s.id === 'nc-3.handoff' && !bad) ? '<br>' + esc(handoffWait(M.I)) : '';
  return `<div class="next${bad ? ' bad' : ''}"><span><b>Next up · ${st ? `${st.n}. ${esc(st.title)}` : ''}</b><br>${esc(what + s.title)}${extra}</span><span class="acts">${run}<a href="#" class="btn small" data-jump="t-${esc(s.id)}">Go to it</a></span></div>`;
}

// The watcher found an existing or similar Atera client/contact and nothing was created: the last 'Match candidates: {json}' note line lists them.
function matchCandidates(I) {
  let last = null; const re = /Match candidates:\s*(\{.*\})/g; let m; const notes = String((I && I.notes) || '');
  while ((m = re.exec(notes))) { try { last = JSON.parse(m[1]); } catch { /* ignore a damaged line */ } }
  return last;
}
function choiceHtml(I) {
  const mc = matchCandidates(I) || {kind: 'customer', candidates: [], allow_new: true};
  const isContact = mc.kind === 'contact', list = (mc.candidates || []);
  const rows = list.map(c => isContact
    ? `<div class="simrow"><span><b>${esc(c.name)}</b> &lt;${esc(c.email || '')}&gt; <span class="sm mute">${esc(c.why || '')} · ${esc(c.score)}%</span></span><button class="pri small" data-choice="cont-existing" data-id="${esc(c.id)}">Use existing contact</button></div>`
    : `<div class="simrow"><span><b>${esc(c.name)}</b> <span class="sm mute">Atera #${esc(c.id)} · ${esc(c.why || '')} · ${esc(c.score)}%</span></span><button class="pri small" data-choice="cust-existing" data-id="${esc(c.id)}" data-name="${esc(c.name)}">Use existing client #${esc(c.id)}</button></div>`).join('');
  const nw = mc.allow_new === false ? '<div class="sm mute" style="margin-top:6px">Atera already has this exact name or domain, so a second one is never created.</div>'
    : `<button class="small" data-choice="${isContact ? 'cont-new' : 'cust-new'}" style="margin-top:6px">${isContact ? 'Create new contact' : 'Create new client anyway'}</button>`;
  return `<div class="card pad panel bad" id="choicepanel"><b>${isContact ? 'A similar contact already exists in Atera.' : 'Atera already has a client like this one.'}</b> Nothing was created. Choose what Grokbot should do; the onboarding continues right after.
    <div class="simlist">${rows}</div>${nw} <button class="small" data-arch="1" style="margin-top:6px">Archive</button></div>`;
}
function ateraHtml(M) {
  const I = M.I, a = ateraState(I); let h = '';
  if (a && a.k === 'pending') h += `<div class="card pad panel"><b>Atera customer: on its way.</b> Grokbot creates it in Atera within about a minute, after checking for an existing customer with the same name or domain. This page updates by itself. If it still says this after 5 minutes, Grokbot's customer watcher is not running.</div>`;
  if (a && a.k === 'review') h += `<div class="card pad panel bad"><b>Possible duplicate in Atera.</b> Nothing was created or changed. The matches are in the onboarding notes below. If one of them is this client, enter its Atera ID; otherwise archive this client.
    <form id="linkf" class="acts" style="margin-top:8px"><input id="aid" name="aid" inputmode="numeric" pattern="[0-9]+" placeholder="Existing Atera customer ID" required style="max-width:240px"><button class="pri">Use this Atera customer</button><button type="button" data-arch="1">Archive</button></form></div>`;
  if (a && a.k === 'choice') h += choiceHtml(I);
  if (a && a.k === 'error') h += `<div class="card pad panel bad"><b>Grokbot could not create the Atera customer.</b> The reason is in the onboarding notes below. Nothing was deleted. <button class="small" data-retry="1">Try again</button></div>`;
  if (a && a.k === 'input') h += `<div class="card pad panel bad"><b>Main contact name and email are required.</b> Nothing was created in Atera. Archive this request and submit it again from + New client, with both the contact name and email filled in.</div>`;
  if (!M.steps.length) h += `<div class="card pad panel"><b>Onboarding not started.</b> Starting adds the ${I.track === 'new-client' ? '24' : ''} steps to this client. Grokbot picks up its next step automatically when earlier steps are complete. <button class="pri small" data-start="1">Start onboarding</button></div>`;
  return h;
}
// ---------- Manual "Send welcome email" (Allen, Dec 11 2026) ----------
// Adding a contact in Atera must never email the client, and neither may this tool or Grokbot. The ONLY welcome email is this one:
// a person clicks the button, confirms in a dialog that names the recipient, and then THEIR OWN mail app opens (mailto:) with the
// email prefilled. They press Send. Nothing here calls Atera or any API, and no routine, queue or auto-run can reach it:
// it exists only as a click handler on a button that a person presses (isTrusted is checked), never as a step, a queue item or a timer.
const WELCOME_EMAIL_OK = e => /^[^@\s,;<>"]+@[^@\s,;<>"]+\.[^@\s,;<>"]+$/.test(String(e || '').trim());
const WELCOME_FALLBACK = {subject: 'Welcome to Your New Technology Partner!', body: 'Hello [CLIENT CONTACT],\n\nWelcome aboard, and thank you for choosing us as your technology partner. We are looking forward to getting started.\n\nHow to get support\n- Email: support@bestit.help opens a service request right away. Please use a descriptive subject line and put as many details as you can in the message.\n- Phone: [SUPPORT PHONE]\n- Client portal: [PORTAL LINK]\n\nIf you are ever unsure of the best way to reach us, just reply to this email.\n\nThank you,\n[YOUR NAME]'};
function welcomeMailFor(I, p) {   // the nc-1.1 welcome template from the catalog (already in the guide), filled the same way as the step's own email
  const cat = catStep(I.track, 'nc-1.1'), em = cat && cat.email ? cat.email : WELCOME_FALLBACK;
  const M = {I, prof: p, steps: []}, m = mailOf(M, {id: 'nc-1.1', email: em});
  return {to: String(p.email || '').trim(), subject: m.subject, body: m.body, note: em.note || ''};
}
function welcomeRowHtml(I, p) {
  if (I.track !== 'new-client') return '';
  const ok = WELCOME_EMAIL_OK(p.email);
  return `<div class="span2 welcomerow"><button type="button" class="small" data-welcome="1"${ok ? '' : ' disabled'} title="${ok ? 'Opens a confirmation first, then your own mail app' : 'Add a valid primary contact email first'}">Send welcome email</button>
    <span class="sm mute">${ok ? `Manual only: asks you to confirm, then opens your mail app with a welcome email to ${esc(String(p.email).trim())}. You press Send. Adding a contact never emails the client.` : 'Add the primary contact email to enable this.'}</span></div>`;
}
function openWelcomeDialog(I, p) {
  const dlg = $('#weDialog'); if (!dlg || !I) return;
  const to = String((p && p.email) || '').trim(); if (!WELCOME_EMAIL_OK(to)) { toast('Add a valid primary contact email first'); return; }
  dlg.dataset.id = I.id; dlg.dataset.to = to;
  $('#weClient').textContent = I.name; $('#weTo').textContent = to; $('#weErr').textContent = '';
  dlg.showModal();
}
function openMailto(url) { location.href = url; }   // one place that leaves the page for the mail app (tests replace it)
function wireWelcomeDialog() {
  const dlg = $('#weDialog'); if (!dlg) return;
  $('#weCancel').onclick = () => dlg.close();
  $('#weForm').onsubmit = async ev => {
    ev.preventDefault();
    if (!ev.isTrusted) return;   // only a real click or key press by a person; never a script
    const I = S.instances.find(i => i.id === dlg.dataset.id), to = dlg.dataset.to || '';
    if (!I || !WELCOME_EMAIL_OK(to)) { dlg.close(); return; }
    const p = S.draft && S.draft.id === I.id ? S.draft.p : model(I).prof;
    if (String(p.email || '').trim() !== to) { $('#weErr').textContent = 'The contact email changed. Close this and click Send welcome email again.'; return; }
    const m = welcomeMailFor(I, p);
    await logEvent(I.id, '', `welcome email: ${S.who} opened their mail app with a welcome email to ${to} (mailto only; nothing was sent by the tool)`);
    dlg.close();
    const enc = encodeURIComponent, url = `mailto:${enc(to)}?subject=${enc(m.subject)}&body=${enc(m.body)}`;
    if (url.length < 1800) { openMailto(url); toast('Your mail app is opening. Check the email and press Send.'); }
    else { await copyText(m.body); openMailto(`mailto:${enc(to)}?subject=${enc(m.subject)}`); toast('The email is long, so the text was copied. Paste it into the new message, then press Send.'); }
    await refresh(true);
  };
}

function setupHtml(M) {
  const I = M.I, p = S.draft && S.draft.id === I.id ? S.draft.p : M.prof, open = S.open.setup ?? M.needDetails, svc = svcList(p);
  const fld = (k, label, type = 'text', cls = '', ph = '') => `<label class="${cls}" for="f-${k}">${label}<input id="f-${k}" data-f="${k}" type="${type}" value="${esc(p[k] || '')}"${ph ? ` placeholder="${ph}"` : ''}></label>`;
  const b = bill(p);
  return `<details class="card plain" id="setup" data-key="setup"${open ? ' open' : ''}><summary><span class="caret">▸</span>Client & agreement ${M.prof.confirmed ? `<span class="pill p-ok">Confirmed</span> <span class="sm mute">${esc(M.prof.by || '')} ${fmt(M.prof.at)}</span>` : '<span class="pill p-warn">Fill in and confirm</span>'}</summary>
  <form id="setupf" class="setup" novalidate><div class="fields">
    <div class="span2 sm mute">Client name: <b>${esc(I.name)}</b> (this exact name is used in Atera${cynetHiddenFor(I) ? '' : ' and Cynet'})</div>
    ${fld('contact', 'Primary contact (gets the reports)')}${fld('email', 'Primary contact email', 'email')}
    ${welcomeRowHtml(I, p)}
    ${fld('phone', 'Main phone', 'tel')}<label for="f-type">Contract type<select id="f-type" data-f="type">${TYPES.map(t => `<option${p.type === t ? ' selected' : ''}>${t}</option>`).join('')}</select></label>
    ${fld('address', 'Site address', 'text', 'span2')}
    ${fld('users', 'Users supported', 'number')}${fld('machines', 'Machines supported * (endpoints to onboard)', 'number')}
    ${brandOf(I) === 'Best Fit IT' ? '<div class="span2 sm mute">Best Fit IT: no monthly or onboarding fee is needed here (billing is skipped).</div>' : `${fld('fee', 'Monthly fee ($) *', 'number')}${fld('onb', 'Onboarding fee ($)', 'number')}`}
    ${fld('start', 'Start date', 'date')}${fld('term', 'Term', 'text', '', '24 months')}
    ${fld('prov', 'Outgoing IT provider', 'text', '', 'Leave blank if none')}${fld('provContact', 'Provider contact name')}
    ${fld('provEmail', 'Provider email', 'email', 'span2')}
    <div class="span2"><label>What we support</label><div class="svc">${SERVICES.filter(([k]) => !(k === 'cynet' && cynetHiddenFor(I))).map(([k, l]) => `<label for="svc-${k}"><input id="svc-${k}" type="checkbox" data-svc="${k}"${svc.includes(k) ? ' checked' : ''}>${l}</label>`).join('')}</div></div>
    <div class="span2 bar2"><span class="sm mute">Atera rank <b>${rank(p)}</b> · contract <b>MSP [${esc(p.type)}]</b>${b ? ` · first invoice <b>${money(b.total)}</b>` : ''}</span>
      <span class="acts">${S.draft && S.draft.id === I.id ? '<button type="button" data-act="discard">Discard changes</button>' : ''}<button class="pri" type="submit">${M.prof.confirmed ? 'Save changes' : 'Confirm details'}</button></span></div>
    <p id="setup-err" class="sm span2 err" role="alert"></p>
    <p class="sm mute span2" style="margin:0">Saved on the onboarding in SharePoint, where Grokbot reads it. Steps for services that are not ticked are marked N/A automatically. Keep the contract and handoff files in SharePoint: Customers / ${esc(I.name)} /</p>
  </div></form></details>`;
}
function ctxHtml(M, v) {
  const p = M.prof, b = bill(p), I = M.I;
  switch (v.id) {
    case 'nc-2.1': return `<div class="kv"><div><span>Display name</span>${esc(I.name)}</div><div><span>Billing contact</span>${esc(p.contact || '-')}<br>${esc(p.email || '')}${p.contactFromAtera ? '<br><span class="sm mute">filled from the Atera contact</span>' : ''}</div><div><span>Terms</span>Net 10</div></div>`;
    case 'nc-1.3': return `<div class="kv"><div><span>Rank</span>${rank(p)} <span class="sm mute">(GOLD over $1,000/mo)</span></div><div><span>Contract</span>MSP [${esc(p.type)}]</div><div><span>SLA / threshold</span>Default / Default</div><div><span>Atera</span>${ateraBadge(I) || '-'}</div></div>`;
    case 'nc-2.invoice': return b ? `<table class="mini"><thead><tr><th>Line</th><th class="r">Amount</th></tr></thead><tbody>
      <tr><td>Managed IT Services, ${esc(b.from)} – ${esc(b.to)} (${b.days} of ${b.dim} days)</td><td class="r">${money(b.pr)}</td></tr><tr><td>Onboarding</td><td class="r">${money(p.onb)}</td></tr>
      <tr><td><b>Total</b> · Net 10 · saved as a draft, you send it</td><td class="r"><b>${money(b.total)}</b></td></tr></tbody></table>` : '<div class="mute">Add the start date and fees in Client & agreement to see the invoice.</div>';
    case 'nc-2.5': return b ? `<div class="kv"><div><span>Amount</span><b>${money(p.fee)}</b> per month</div><div><span>Schedule</span>Monthly on the 20th</div><div><span>First run</span>${esc(b.rec)}</div><div><span>Terms</span>Net 10, emailed automatically</div></div>` : '';
    case 'nc-4.1': { const l = installLink(M); return l ? `<div class="link"><b>Install link</b><code>${esc(l)}</code><button class="small" data-copy="${esc(l)}">Copy</button></div>` : ''; }
    case 'nc-4.2':
    case 'nc-3.agents':
    case 'nc-3.3': {
      const html = machinesHtml(M, v);
      if (html) return html;
      return '<div class="mute">Add the number of machines in Client & agreement so Grokbot can compare the count. The machine list appears here after the next agent check.</div>';
    }
    case 'nc-6.reports': if (cynetHiddenFor(I)) return `<div class="kv"><div><span>Atera</span>System at a Glance, Customer Health, Agent Health</div><div><span>Schedule</span>1st of every month</div><div><span>Sent to</span>${esc(p.contact || '-')}<br>${esc(p.email || 'no email on file')}</div></div>`;
    case 'nc-6.reports': return `<div class="kv"><div><span>Atera</span>System at a Glance, Customer Health, Agent Health</div><div><span>Cynet</span>${svcList(p).includes('cynet') ? 'Monthly security summary' : 'Not in scope'}</div><div><span>Schedule</span>1st of every month</div><div><span>Sent to</span>${esc(p.contact || '-')}<br>${esc(p.email || 'no email on file')}</div></div>`;
    case 'nc-3.handoff': return `<div class="snote">${esc(handoffWait(I))}</div>`;
  }
  return '';
}
const MAIL_STEP_IDS = new Set(['nc-1.1', 'nc-1.2', 'nc-4.access', 'nc-4.1', 'nc-4.9', 'nc-4.10', 'ne-9']);
const isMailStep = v => !!(v && (v.email || MAIL_STEP_IDS.has(v.id)));
const SENT_MARK = /Email sent by hand\.\s*sent_by:\s*(.*?);\s*sent_at:\s*(\S+)/i;
const fmtSent = t => t ? new Date(t).toLocaleString([], {month: 'short', day: 'numeric', year: 'numeric', hour: 'numeric', minute: '2-digit'}) : '';
function sentInfo(v) {
  if (!v) return null;
  const notes = parseNotes(v.notes);
  for (let i = notes.length - 1; i >= 0; i--) {
    const m = String(notes[i].text || '').match(SENT_MARK);
    if (m) return {by: m[1].trim() || notes[i].who || '', at: m[2]};
  }
  if (v.status === 'done' && (v.statusBy || v.statusAt)) return {by: v.statusBy || '', at: v.statusAt};
  return null;
}
const sentLabel = info => info ? `Sent by ${info.by || 'someone'} on ${fmtSent(info.at)}` : '';
function markEmailSent(id) {
  const s = findStep(id); if (!s) return;
  const I = curInst();
  if (I && !(buildSteps(I).find(x => x.id === id) || {}).current) { toast('Finish the earlier step first'); return; }
  if (I) {
    const open = checklistOpen(stepView(I, s), s);
    if (open.length) { S.open['t-' + id] = true; render(); toast('Finish or N/A the checklist first (' + open.length + ' item' + (open.length === 1 ? '' : 's') + ' left). N/A items do not block this step.'); return; }
  }
  const at = nowIso();
  const line = `Email sent by hand. sent_by: ${S.who}; sent_at: ${at}`;
  setStatus(id, 'done', {notes: appendNote(s.notes, line), what: `email marked as sent. sent_by: ${S.who}; sent_at: ${at}`});
  toast('Marked as sent');
}
function undoEmailSent(id) {
  const s = findStep(id); if (!s) return;
  setStatus(id, 'todo', {notes: appendNote(s.notes, 'Sent mark undone.'), what: 'email sent mark undone'});
  toast('Sent mark undone');
}
function mailOf(M, v) {
  const I = M.I, p = M.prof;
  const fill = t => String(t || '').replace(/\[(CLIENT|EMPLOYEE) NAME\]/g, I.name).split('[CLIENT CONTACT]').join(first(p.contact) || '[CLIENT CONTACT]')
    .split('[PROVIDER CONTACT]').join(first(p.provContact) || p.prov || '[PROVIDER CONTACT]').split('[YOUR NAME]').join(S.who && S.who !== 'unknown' ? S.who : '[YOUR NAME]')
    .split('[INSTALL LINK]').join(installLink(M) || '[INSTALL LINK]');
  if (v.email) {
    const to = v.id === 'nc-1.2' ? p.provEmail : p.email;
    let body = fill(v.email.body); if (p.contact) body = body.replace(/^Hello Team!/, `Hello ${first(p.contact)} and team!`);
    return {to, subject: fill(v.email.subject), body, note: v.email.note || ''};
  }
  const rb = RUNBOOK[v.id], opt = rb && p['eq_' + rb.k];
  if (!opt || !rb.opts[opt]) return null;
  return {to: p.provEmail, subject: `${I.name}: ${rb.what} transfer to AlphaCIS`, note: 'Send after the introduction email. Credentials must never be sent by plain email.',
    body: `Hello ${first(p.provContact) || p.prov || ''},\n\nAs part of moving ${I.name} to AlphaCIS, we need to take over their ${rb.ask} (${opt}).\n\nPlease complete these steps:\n${rb.opts[opt].map((s, i) => `${i + 1}. ${s}`).join('\n')}\n\nIf you have questions, reply to support@bestit.help and we'll set up a quick call.\n\nThank you,\n${S.who && S.who !== 'unknown' ? S.who : '[YOUR NAME]'}`};
}
function mailHtml(v, m, sent) {
  const left = [...new Set((m.subject + m.body).match(/\[[A-Z ]{4,}\]/g) || [])];
  const mark = sent
    ? `<span class="sent-by">${esc(sentLabel(sent))}</span><button type="button" class="small" data-unsent="${esc(v.id)}">Undo</button>`
    : (v.current ? `<button type="button" class="pri" data-sent="${esc(v.id)}">Mark as sent</button>` : '');
  return `<div class="mail"><div class="mh"><div><b>To:</b> ${esc(m.to || '(no address yet: add it in Client & agreement)')}</div><div><b>Subject:</b> <span data-subj="${esc(v.id)}">${esc(m.subject)}</span></div></div>
    ${m.note || left.length ? `<div class="mn">${left.length ? `Still to fill in: ${esc(left.join(', '))}. ` : ''}${esc(m.note)}</div>` : ''}
    <textarea id="m-${esc(v.id)}" data-mailbody="${esc(v.id)}" rows="${Math.min(14, m.body.split('\n').length + 1)}" aria-label="Email body">${esc(m.body)}</textarea>
    <div class="ma"><button type="button" class="small" data-copymail="${esc(v.id)}">Copy email</button><button type="button" class="small" data-mail="${esc(v.id)}" data-to="${esc(m.to || '')}">Open in mail app</button>${mark}</div></div>`;
}
function stepBody(M, v) {
  const mail = isMailStep(v), sent = mail && v.state === 'done' ? (sentInfo(v) || (v.statusBy || v.statusAt ? {by: v.statusBy || 'someone', at: v.statusAt} : null)) : null;
  const closed = v.state === 'done' || v.state === 'na', parts = [], L = (t, a, cls) => a && a.length ? `<div class="${cls || ''}"><b>${t}</b><ol>${a.map(x => `<li>${esc(x)}</li>`).join('')}</ol></div>` : '';
  if (v.id === DATA_STEP && M.I.track === 'new-client') parts.push(ateraDataPanelHtml(M.I, v));
  if (v.id === 'nc-3.3' && M.I.track === 'new-client') parts.push(cynetPushPanelHtml(M.I));   // the on-demand button sits at the top of the step
  const ctx = ctxHtml(M, v); if (ctx) parts.push(ctx);
  const rb = RUNBOOK[v.id];
  if (rb && M.I.track === 'new-client') parts.push(`<label for="eq-${esc(v.id)}">${rb.label}<select id="eq-${esc(v.id)}" data-equip="${esc(v.id)}" style="max-width:420px"><option value="">Choose…</option>${Object.keys(rb.opts).map(o => `<option${M.prof['eq_' + rb.k] === o ? ' selected' : ''}>${esc(o)}</option>`).join('')}</select></label>`);
  const m = mailOf(M, v) || (mail && !rb ? {to: '', subject: v.title, body: '', note: ''} : null);
  if (m) parts.push(mailHtml(v, m, sent)); else if (rb) parts.push('<div class="sm mute">Pick the equipment to get the email to the old provider.</div>');
  if (v.gate && !closed && v.act) parts.push(`<div class="held"><b>${v.hold ? 'Held for approval.' : 'Approval needed.'}</b> ${esc(v.gateLabel)} ${v.approved ? `<span class="pill p-ok">Approved by ${esc(v.approvedBy || '')}</span> <button class="small" data-appr="${esc(v.id)}" data-v="0">Withdraw</button>` : `<button class="small pri" data-appr="${esc(v.id)}" data-v="1">Approve</button>`}</div>`);
  else if (v.autoOk && !closed && v.act) parts.push(`<div class="sm mute">No approval needed (${esc(v.autoWhy)} requester). Duplicate checks still stop the change.</div>`);
  if (shownResult(v)) parts.push(`<div><b class="lbl">Grokbot result</b><pre class="res">${esc(shownResult(v))}</pre></div>`);
  const how = (v.bot ? L('What Grokbot does', v.method, 'g') : '') + L(v.bot ? 'To do it by hand' : 'Steps', v.guide);
  if (how) parts.push(`<div class="how">${how}</div>`);
  if (v.human) parts.push(`<div class="sm"><b>You or the client:</b> ${esc(v.human)}</div>`);
  if (v.done) parts.push(`<div class="doneline"><b>Done when:</b> ${esc(v.done)}</div>`);
  const ck = checklistHtml(v); if (ck) parts.push(ck);
  parts.push(`<div><b class="lbl">Notes</b>${notesHtml(v.notes || '', `data-key="${esc(v.id)}" id="n-${esc(v.id)}"`)}</div>`);
  const b = [];
  if (v.id === 'nc-3.3' && M.I.track === 'new-client') parts.push(cynetToggleHtml(M.I, true) + (v.manualInstall ? '<div class="sm mute">Install Cynet by hand on each machine below and tick it Done (or N/A). New Atera machines appear as new unticked boxes.</div>' : ''));
  if (v.anytime) parts.push(`<div class="sm mute"><span class="pill p-blue">Runs anytime</span> This step does not wait for earlier steps or sections, and later steps do not wait for it. ${v.id === 'nc-3.1' ? 'It needs only the Atera customer link (the Cynet group is named exactly like the Atera customer).' : v.id === 'nc-3.3' ? (v.manualInstall ? (cynetMasterOff() ? 'Cynet push paused. ' : 'Manual install: Grokbot never pushes Cynet to this client. ') : '') + 'It goes out only to the machines Atera shows for this client, once the Cynet group exists and Atera shows at least one machine.' : v.id === DATA_STEP ? 'It waits only for the Atera customer link. Partially complete counts as complete, so it never holds up a later step.' : 'It counts the machines that checked in to the client\'s Cynet group.'}</div>`);
  if (v.state === 'blocked') parts.push(`<div class="sm mute">${esc(waitLabel(M.I, new Map(M.steps.map(s => [s.id, s])), v.waiting, v))}</div>`);
  const canTick = v.act || v.state === 'partial';
  if (mail && sent) {
    b.push(`<span class="sent-by">${esc(sentLabel(sent))}</span><button type="button" class="small" data-unsent="${esc(v.id)}">Undo</button>`);
  } else if (v.state === 'done') {
    b.push(`<button type="button" class="small" data-stat="${esc(v.id)}" data-v="todo">Reopen</button>`);
  } else if (v.state === 'na') {
    b.push(`<button type="button" class="small" data-stat="${esc(v.id)}" data-v="todo">Reopen</button>`);
  } else if (canTick) {
    if (v.state === 'partial') b.push(`<button type="button" class="small" data-stat="${esc(v.id)}" data-v="todo">Reopen</button>`);
    if (v.act && v.state === 'paused') {
      b.push(`<button type="button" class="small" data-resume="${esc(v.id)}">Resume</button>`);
    } else if (v.act) {
      if (v.bot && v.botQueue === 'queued') b.push(`<button type="button" class="small" data-pause="${esc(v.id)}">Pause</button>`);
      else if (v.bot && v.state === 'ready' && v.id !== DATA_STEP) {
        if (autoRunOf(M.I)) b.push(`<button type="button" class="small" data-pause="${esc(v.id)}">Pause</button>`);
        b.push(`<button type="button" class="small grok" data-q="one" data-step="${esc(v.id)}"${v.gate && !v.approved ? ' disabled title="Approve it first"' : ''}>Run now</button>`);
      } else if (v.bot && v.id !== DATA_STEP && ['failed', 'needs'].includes(v.state)) b.push(`<button type="button" class="small grok" data-q="one" data-step="${esc(v.id)}"${v.gate && !v.approved ? ' disabled title="Approve it first"' : ''}>Run now</button>`);
      if (v.state !== 'needs' && v.state !== 'partial') b.push(`<button type="button" class="small" data-stat="${esc(v.id)}" data-v="needs_input">Needs input</button>`);
    }
    if (mail && v.current) b.push(`<button type="button" class="pri" data-sent="${esc(v.id)}">Mark as sent</button>`);
    else if (!mail) {
      if (v.state !== 'partial' && (v.id === 'nc-4.2' || v.id === 'nc-3.agents')) b.push(`<button type="button" class="small" data-stat="${esc(v.id)}" data-v="partial">Partially complete</button>`);
      b.push(`<button type="button" class="small pri" data-stat="${esc(v.id)}" data-v="done">${v.id === 'nc-4.2' || v.id === 'nc-3.agents' || v.state === 'partial' ? 'Complete' : (v.bot ? 'Mark done (did it by hand)' : 'Mark done')}</button>`);
    }
  }
  if (v.state !== 'done' && v.state !== 'na') b.push(`<button type="button" class="small" data-stat="${esc(v.id)}" data-v="skipped" title="N/A or skip if this is not available or not required">N/A / Skip</button>`);
  parts.push(`<div class="acts">${b.join('')}<span class="sm mute" style="margin-left:auto">${v.updatedBy ? `Last change: ${esc(v.updatedBy)} · ${fmt(v.updatedAt)}` : ''}</span></div>`);
  return parts.join('');
}
// Why a step needs input: the bot result (the reason the bot wrote when it set needs_input), else the last note that is not an
// informational line (auto-policy approval note, auto-queue note). Approval notes are never a reason for needs_input.
const INFO_NOTE = [/^auto-policy:/i, /^Auto-queued for Grokbot/i];
const shownResult = v => { const t = String((v && v.botResult) || ''); if (!curCynetHidden()) return t;
  return t.split('\n').map(l => l.split(/(?<=\.)\s+/).filter(x => !RETIRED_TEXT.test(x)).join(' ')).filter(l => l.trim()).join('\n'); };
function needsReason(v) {
  const r = shownResult(v).trim().split('\n')[0];
  if (r) return r;
  const ns = visibleNoteEntries(v.notes).filter(n => !INFO_NOTE.some(re => re.test(String(n.text || '').trim())));
  return ns.length ? String(ns[ns.length - 1].text || '').split('\n')[0] : '';
}
function stepRow(M, v) {
  const key = 't-' + v.id, cls = STEP_CLS[v.state] || '', mail = isMailStep(v);
  const auto = v.state === 'na' && String(v.notes || '').includes(AUTO_SKIP);
  const sent = mail && v.state === 'done' ? (sentInfo(v) || (v.statusBy || v.statusAt ? {by: v.statusBy || 'someone', at: v.statusAt} : null)) : null;
  let sub = v.state === 'na' ? (auto ? "Not in this client's agreement" : 'Marked N/A') : v.state === 'blocked' ? waitLabel(M.I, new Map(M.steps.map(s => [s.id, s])), v.waiting, v)
    : v.state === 'paused' ? 'Paused — Grokbot will not start this until you resume it' : v.state === 'queued' ? 'Queued for Grokbot' : v.state === 'working' ? 'Grokbot is working on it' : v.state === 'failed' ? 'Grokbot could not finish: open for the result'
    : v.state === 'needs' ? 'Needs input' + (needsReason(v) ? ': ' + needsReason(v) : '')
    : v.state === 'partial' ? (shownResult(v).trim().split('\n')[0] || '')
    : v.state === 'done' && sent ? sentLabel(sent)
    : v.state === 'done' ? (shownResult(v).split('\n')[0] || (v.statusBy ? `Done by ${v.statusBy} ${fmt(v.statusAt)}` : 'Done'))
    : v.gate && !v.approved ? 'Waiting for approval' : mail || v.email || mailOf(M, v) ? 'Email ready to send' : v.manualInstall ? (cynetMasterOff() ? 'Cynet push paused: install by hand, tick each machine' : 'Grokbot pushes Cynet: Off. Install by hand, tick each machine') : v.bot && autoRunOf(M.I) ? 'Grokbot will start this automatically' : v.bot ? 'Ready for Grokbot' : 'Ready';
  if (v.id === 'nc-3.handoff' && !['done', 'na', 'blocked', 'failed', 'needs', 'paused'].includes(v.state)) sub = handoffWait(M.I);
  const mark = mail && v.current && v.state !== 'done' && v.state !== 'na' ? ` <button type="button" class="small pri" data-sent="${esc(v.id)}">Mark as sent</button>` : '';
  const naBtn = (v.state !== 'done' && v.state !== 'na') ? ` <button type="button" class="small" data-stat="${esc(v.id)}" data-v="skipped" title="N/A or skip if this is not available or not required">N/A / Skip</button>` : '';
  const open = S.open[key] ?? (mail && v.state !== 'done' && v.state !== 'na');
  const ckProg = checklistProgress(v);
  const ckBit = ckProg && ckProg.open && v.state !== 'na' ? ` <span class="pill p-warn">${ckProg.open} checklist ${ckProg.open === 1 ? 'item' : 'items'} left</span>` : '';
  const naPill = v.state === 'na' ? '<span class="pill">N/A</span> ' : '';
  const pausePill = v.manualInstall && v.state !== 'done' && v.state !== 'na' ? `<span class="pill p-warn">${cynetMasterOff() ? 'Cynet push paused' : 'Manual install'}</span> ` : '';
  const anyPill = pausePill + (v.anytime && v.state !== 'done' && v.state !== 'na' ? '<span class="pill p-blue" title="Not held up by earlier steps or sections">Runs anytime</span> ' : '');
  const subInner = anyPill + (v.state === 'partial'
    ? `<span class="pill partial">Partially complete</span>${sub ? ` <span class="part-counts">${esc(sub)}</span>` : ''}`
    : (naPill + esc(sub))) + ckBit;
  const dot = v.state === 'done' ? '✓' : v.state === 'na' ? '–' : v.state === 'partial' ? '◑' : cls === 'failed' ? '!' : '';
  return `<details class="task ${cls}" data-key="${key}" id="${key}"${open ? ' open' : ''}><summary><span class="dot">${dot}</span><span><span class="caret">▸</span>${esc(v.title)}</span>${owner(v)}<span class="sub">${subInner}${mark}${naBtn}</span></summary>
    <div class="tbody">${stepBody(M, v)}</div></details>`;
}
function stageHtml(M, s) {
  const v = stageState(s), isCur = M.cur === s && v !== 'done', open = S.open['st-' + s.id] ?? (isCur || v === 'failed');
  const d = s.steps.filter(x => FINS(x.state, x.id)).length, q = queueable(s.steps).filter(x => !x.gate || x.approved).length;
  const who = s.steps.some(x => x.bot) && s.steps.some(x => x.manual) ? 'Team + Grokbot' : s.steps.some(x => x.bot) ? 'Grokbot' : 'Team';
  const b = M.stages.length && s.id === 'billing' && bill(M.prof) ? `<div class="sm" style="padding:10px 0 2px">First invoice <b>${money(bill(M.prof).total)}</b> · then <b>${money(M.prof.fee)}/mo</b> on the 20th from ${esc(bill(M.prof).rec)}</div>` : '';
  return `<details class="card ${v === 'done' || v === 'skip' ? 'done' : v === 'failed' ? 'failed' : isCur ? 'cur' : ''}" id="st-${s.id}" data-key="st-${s.id}"${open ? ' open' : ''}>
    <summary class="chead"><div class="num">${v === 'done' ? '✓' : v === 'skip' ? '–' : s.n}</div>
      <div><h2><span class="caret">▸</span>${s.n}. ${esc(s.title)}</h2>${s.blurb ? `<div class="sm mute">${v === 'skip' ? "Skipped: not in this client's agreement." : esc(s.blurb)}</div>` : ''}</div>
      <div class="cact"><span class="sm mute">${d}/${s.steps.length}</span>${q ? `<button class="grok small" data-q="stage" data-stage="${s.id}">Run now (${q})</button>` : `<span class="pill ${who === 'Team' ? '' : 'p-bot'}">${who}</span>`}</div></summary>
    <div class="cbody">${s.note ? `<div class="snote">${esc(s.note)}</div>` : ''}${b}${s.steps.map(x => stepRow(M, x)).join('')}</div></details>`;
}
function pageHtml(M) {
  const I = M.I, T = S.catalog.tracks[I.track], p = M.prof;
  const sub = I.track === 'new-client' ? `MSP [${esc(p.type)}] · Atera rank ${rank(p)}${p.start ? ' · starts ' + esc(p.start) : ''}${p.machines ? ' · ' + esc(p.machines) + ' machines' : ''}` : esc(T ? T.title : I.track);
  return `<div class="head"><a href="#/" class="sm">← All clients</a>
    <div class="headrow"><div><h1>${esc(I.name)}</h1><div class="sm mute">${sub}</div>${I.track === 'new-client' ? '<div class="sm mute">Sections run in order; the next section starts only when this one is complete.</div>' : ''}</div>
      <div class="acts">${ateraBadge(I)}${ticketBadge(I)}<span class="pill ${STATUS_CLS[M.status] || ''}">${esc(M.status)}</span><span class="bigpct">${M.P.percent}%</span></div></div>
    <label class="check autorun"><input type="checkbox" data-autorun="1"${autoRunOf(I) ? ' checked' : ''}> Auto-run: ${autoRunOf(I) ? 'On' : 'Paused'}</label>
    <div class="sm mute" style="margin-top:4px">Grokbot picks up its next step automatically when earlier steps are complete.</div>
    ${I.track === 'new-client' && !cynetHiddenFor(I) ? cynetToggleHtml(I) : ''}
    ${I.track === 'new-client' ? `<label class="check autorun">Company / brand <select data-brand="1">${BRANDS.map(b => `<option${b === brandOf(I) ? ' selected' : ''}>${esc(b)}</option>`).join('')}</select>${brandOf(I) === 'Best Fit IT' ? ' <span class="sm mute">QuickBooks and billing steps are N/A</span>' : ''}</label>` : ''}
    ${M.stages.length ? trackerHtml(M, true) : ''}</div>
  ${nextHtml(M)}${ateraHtml(M)}${I.track === 'new-client' ? setupHtml(M) : ''}
  ${M.stages.map(s => stageHtml(M, s)).join('')}
  <details class="card plain" data-key="inotes"${S.open.inotes ? ' open' : ''}><summary><span class="caret">▸</span>Onboarding notes <span class="sm mute">(Grokbot reads these)</span></summary><div class="cbody">${notesHtml(I.notes || '', 'data-inst="notes"')}</div></details>
  <details class="card plain" data-key="addstep"${S.open.addstep ? ' open' : ''}><summary><span class="caret">▸</span>Add a step</summary><div class="cbody">
    <form id="addf" class="fields" style="padding-top:10px"><label class="span2" for="as-title">Step title<input id="as-title" name="title" required maxlength="250"></label>
    <label for="as-section">Stage / section<input id="as-section" name="section" value="Custom" maxlength="120"></label>
    <label for="as-tag">Who does it<select id="as-tag" name="tag">${TAGS.map(t => `<option value="${t}">${TAG_OPT[t]}</option>`).join('')}</select></label>
    <label class="span2" for="as-guide">Steps, one per line (optional)<textarea id="as-guide" name="guide" rows="3"></textarea></label>
    <div class="span2"><button class="pri">Add step</button></div></form></div></details>
  <details class="card plain" data-key="activity"${S.open.activity ? ' open' : ''}><summary><span class="caret">▸</span>Activity</summary><div class="cbody log">${S.events.filter(e => !(cynetHiddenFor(I) && (CYNET_STEPS.has(e.stepId) || RETIRED_TEXT.test(String(e.what || '')) || RETIRED_TEXT.test(stepTitle(I, e.stepId || ''))))).slice().sort((a, b) => String(b.ts).localeCompare(String(a.ts))).slice(0, 60)
    .map(e => `<div><span class="mute">${fmt(e.ts)} · ${esc(e.who)} · </span>${e.stepId ? esc(stepTitle(I, e.stepId)) + ': ' : ''}${esc(e.what)}</div>`).join('') || '<div class="mute">No activity yet.</div>'}</div></details>
  <details class="card plain danger" data-key="danger"${S.open.danger ? ' open' : ''}><summary><span class="caret">▸</span>Danger zone</summary><div class="cbody">
    <p class="sm" style="margin:0 0 8px"><b>Remove from tool</b> deletes this onboarding (its steps and activity) from this tool only. Atera, QuickBooks and Cynet records, and any Atera ticket, are not touched.</p>
    <button class="small bad" data-rm="1">Remove from tool…</button></div></details>
  <div class="acts" style="margin-top:16px"><button class="small" data-arch="1">${I.archived ? 'Unarchive client' : 'Archive client'}</button><span class="sm mute">Created by ${esc(I.createdBy || '')} ${fmt(I.createdAt)} · last change ${esc(I.updatedBy || '')} ${fmt(I.updatedAt)}</span></div>`;
}

// ---------- guide presence (heartbeat + Refresh; one replaceable Notes line, no event log) ----------
function guideOpenAndVisible() {
  return !!(S.store && S.cur && curInst() && document.visibilityState === 'visible' && !document.hidden);
}
async function syncInstFromStore(I) {
  if (!I || !S.store) return I;
  try {
    if (S.store.db && S.store.db.instances) {
      const raw = S.store.db.instances.find(x => x.itemId === I.itemId || x.id === I.id);
      if (raw) {
        if (raw.etag) I.etag = raw.etag;
        if (raw.notes != null) I.notes = raw.notes;
      }
      return I;
    }
    const got = await S.store.req('GET', S.store.lp('instances') + `/items/${I.itemId}?$select=id,eTag&$expand=fields`);
    if (got && got.eTag) I.etag = got.eTag;
    const mapped = got && fromItem('instances', got);
    if (mapped && mapped.notes != null) I.notes = mapped.notes;
  } catch (e) { /* keep the local copy */ }
  return I;
}
async function writeGuidePresence(opts) {
  const wantRefresh = !!(opts && opts.refresh);
  if (!S.store || !S.cur) return false;
  if (!wantRefresh && !guideOpenAndVisible()) return false;
  let I = curInst();
  if (!I) return false;
  const viewed = nowIso();
  const refreshAt = wantRefresh ? viewed : undefined;
  const attempt = async () => {
    I = curInst();
    if (!I) return false;
    const notes = writePresenceLine(I.notes, viewed, refreshAt);
    await S.store.update('instances', I, {notes, updatedBy: S.who, updatedAt: viewed});
    I.notes = notes;
    I.updatedBy = S.who;
    I.updatedAt = viewed;
    await syncInstFromStore(I);
    return true;
  };
  try { return await attempt(); }
  catch (e) {
    if (!(e instanceof ConflictError)) { console.warn('presence write failed', e); return false; }
    try {
      const d = await S.store.load(S.cur);
      S.instances = d.instances; S.steps = d.steps; S.events = d.events;
      return await attempt();
    } catch (e2) { console.warn('presence write failed', e2); return false; }
  }
}
function tickPresence() {
  if (S._presenceWriting) return;
  if (!guideOpenAndVisible()) return;
  S._presenceWriting = true;
  writeGuidePresence({}).finally(() => { S._presenceWriting = false; });
}
function startPresenceHeartbeat() {
  clearInterval(S.presenceTimer);
  document.removeEventListener('visibilitychange', onPresenceVisibility);
  document.addEventListener('visibilitychange', onPresenceVisibility);
  S.presenceTimer = setInterval(tickPresence, 60000);
  tickPresence();
}
function onPresenceVisibility() {
  if (document.visibilityState === 'visible') tickPresence();
}
function stopRefreshWait(ok) {
  if (S.refreshPoll) { clearInterval(S.refreshPoll); S.refreshPoll = null; }
  S.refreshing = null;
  if (ok === false) toast('Still waiting for a machine check. Try Refresh again in a moment.');
  render();
}
function checkRefreshDone() {
  if (!S.refreshing) return true;
  const I = curInst();
  if (!I || I.id !== S.refreshing.id) { stopRefreshWait(); return true; }
  const M = model(I);
  const ts = latestCheckedAt(M);
  if (ts && (!S.refreshing.checkedAt || String(ts) > String(S.refreshing.checkedAt))) {
    stopRefreshWait();
    return true;
  }
  if (Date.now() - S.refreshing.since > 120000) { stopRefreshWait(false); return true; }
  return false;
}
function mockBumpCheckedAt() {
  const I = curInst();
  if (!I || !S.store || !S.store.db) return;
  const ts = nowIso();
  for (const sid of Object.keys(AGENT_PARTIAL_IDS)) {
    const s = S.store.db.steps.find(x => x.instanceId === I.id && x.id === sid);
    if (!s) continue;
    s.detail = Object.assign({}, detailObj(s), {checked_at: ts});
    s.updatedAt = ts;
    s.updatedBy = 'Grokbot';
  }
}
async function requestMachineRefresh() {
  const I = curInst();
  if (!I) return;
  const M = model(I);
  S.refreshing = {id: I.id, since: Date.now(), checkedAt: latestCheckedAt(M)};
  render();
  const ok = await writeGuidePresence({refresh: true});
  if (!ok) { stopRefreshWait(false); return; }
  if (S.refreshPoll) clearInterval(S.refreshPoll);
  if (MOCK) setTimeout(() => { mockBumpCheckedAt(); refresh(true).then(() => checkRefreshDone()); }, 800);
  S.refreshPoll = setInterval(async () => {
    try { await refresh(true); } catch (e) { console.warn('refresh poll failed', e); }
    checkRefreshDone();
  }, 10000);
}

// ---------- mutations (same writes as v2) ----------
async function act(fn) {
  S.busy = true;
  try { await fn(); banner(''); }
  catch (e) {
    console.error(e);
    if (e instanceof ConflictError) banner('Someone else changed this at the same time. The latest version is loaded: check it and redo your change.', true);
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
const STATUS_WHAT = {done: 'marked done', todo: 'reopened', skipped: 'marked N/A', needs_input: 'needs input', in_progress: 'in progress', partial: 'marked partially complete'};
const setStatus = (k, st, extra) => act(async () => {
  const I = curInst(), s = findStep(k), v = s && stepView(I, s);
  if (v && st === 'done' && v.gate && !s.approved) throw new Error(v.hold ? 'This step is held: approve it first, then mark it done.' : 'Your account is not on @alphacis.com or a guest, so approve it first, then mark it done.');
  if (v && st === 'done' && v.manualInstall && !checklistItems(v).length) throw new Error('Grokbot has not listed the Atera machines yet (it does this within a minute). Try again shortly, or mark the step N/A.');
  if (v && st === 'done') {
    const open = checklistOpen(v, s);
    if (open.length) {
      S.open['t-' + k] = true;
      throw new Error('Finish or N/A the checklist first (' + open.length + ' item' + (open.length === 1 ? '' : 's') + ' left). N/A items do not block this step.');
    }
  }
  const patch = Object.assign({status: st, statusBy: S.who, statusAt: nowIso()}, st === 'todo' ? {botQueue: ''} : {}, extra || {});
  const what = patch.what; delete patch.what;
  await patchStep(k, patch, what || STATUS_WHAT[st] || 'status → ' + st);
});
async function queueSteps(list) {
  const I = curInst();
  for (const s of list) {
    const row = findStep(s.id); if (!row) continue;
    const v = stepView(I, row); if (v.manual) continue;               // manual steps (all client emails) can never be queued for Grokbot
    const p = policyNow();
    // the requester's e-mail is kept in ApprovedBy of the step (it is NOT an approval): botctl re-checks the policy from it
    await patchStep(s.id, Object.assign({botQueue: 'queued'}, row.status === 'needs_input' ? {status: 'todo'} : {}, v.gated && S.email && !row.approved ? {approvedBy: S.email} : {}),
      'queued for Grokbot' + (v.autoOk ? ` (no approval needed: ${p.why} requester)` : ''));
  }
}
async function patchInst(patch, what) {
  const I = curInst();
  await S.store.update('instances', I, Object.assign({}, patch, {updatedBy: S.who, updatedAt: nowIso()}));
  await logEvent(I.id, '', what);
}
async function saveProfile(I, p, what) {
  const clean = Object.assign({}, p); delete clean.confirmed; delete clean.by; delete clean.at;
  await patchInst({notes: appendNote(I.notes, profileText(clean))}, what);
  if (I.track !== 'new-client') return;
  await syncAgreement(I, p);
}
async function syncAgreement(I, p) {
  p = p || profileOf(I);
  if (!I || I.track !== 'new-client' || !p.confirmed) return 0;
  let n = 0;
  for (const row of instSteps(I.id)) {                           // N/A the steps for services outside the agreement, and bring them back when added
    if (!SVC_OF[row.id]) continue;
    const ok = inScope(p, row.id), notes = String(row.notes || ''), autoSkipped = row.status === 'skipped' && notes.lastIndexOf(AUTO_SKIP) > notes.lastIndexOf(AUTO_BACK);
    const running = row.botQueue === 'running';
    if (!ok && !running && row.status !== 'skipped' && row.status !== 'done') {
      await patchStep(row.id, {status: 'skipped', statusBy: S.who, statusAt: nowIso(), botQueue: '', notes: appendNote(row.notes, AUTO_SKIP)}, 'N/A: not in the agreement');
      n++;
    }
    if (ok && autoSkipped) {
      await patchStep(row.id, {status: 'todo', statusBy: S.who, statusAt: nowIso(), notes: appendNote(row.notes, AUTO_BACK)}, 'back in the agreement');
      n++;
    }
  }
  return n;
}
async function copyText(t) {
  try { await navigator.clipboard.writeText(t); return true; }
  catch { const ta = document.createElement('textarea'); ta.value = t; document.body.append(ta); ta.select(); let ok = false; try { ok = document.execCommand('copy'); } catch {} ta.remove(); return ok; }
}
let toastT; function toast(m) { const el = $('#toast'); el.textContent = m; el.hidden = false; clearTimeout(toastT); toastT = setTimeout(() => el.hidden = true, 2600); }

// ---------- events (delegated, so they survive re-renders) ----------
function jump(id) {
  const el = document.getElementById(id); if (!el) return;
  const card = el.closest('details.card'); if (card && card !== el) { card.open = true; S.open[card.dataset.key] = true; }
  if (el.tagName === 'DETAILS') { el.open = true; S.open[el.dataset.key] = true; }
  el.scrollIntoView({behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth', block: 'start'});
}
function wireEvents() {
  document.addEventListener('click', e => { if (e.target.closest('summary button')) e.preventDefault(); }, true);
  document.addEventListener('toggle', e => { const k = e.target.dataset && e.target.dataset.key; if (k) S.open[k] = e.target.open; }, true);
  document.addEventListener('keydown', e => {
    if (e.key === 'Enter' && e.target.dataset && e.target.dataset.open) { S.open = {}; location.hash = e.target.dataset.open; }
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter' && e.target.closest && e.target.closest('.addnote')) { e.preventDefault(); act(() => addNoteFrom(e.target)); }
  });
  document.addEventListener('click', async e => {
    const t = e.target.closest('button,a[data-jump],a[data-act],tr[data-open]'); if (!t || !$('#view').contains(t)) return;
    const d = t.dataset, I = curInst();
    if (d.open) { S.open = {}; S.draft = null; location.hash = d.open; return; }
    if (d.jump) { e.preventDefault(); jump(d.jump); return; }
    if (d.act === 'newcust') { clearCustErrors(); S_SIM = {cchoice: '', kchoice: '', userC: false}; renderSimilar(); $('#custDialog').showModal(); const n = $('#custf [name=name]'); if (n) n.focus(); return; }
    if (d.act === 'other') { $('#addDialog').showModal(); return; }
    if (d.act === 'arch') { e.preventDefault(); S.showArch = !S.showArch; render(); return; }
    if (d.copy) { toast(await copyText(d.copy) ? 'Copied' : 'Select the text and copy it'); return; }
    if (t.closest('.addnote')) { act(() => addNoteFrom(t)); return; }
    if (!I) return;
    if (d.act === 'discard') { S.draft = null; render(); return; }
    if (d.copymail) { const v = d.copymail; toast(await copyText(`Subject: ${$(`[data-subj="${CSS.escape(v)}"]`).textContent}\n\n${$('#m-' + CSS.escape(v)).value}`) ? 'Email copied' : 'Select the text and copy it'); return; }
    if (d.mail) {
      const subj = $(`[data-subj="${CSS.escape(d.mail)}"]`).textContent, body = $('#m-' + CSS.escape(d.mail)).value, to = encodeURIComponent(d.to || '');
      const url = `mailto:${to}?subject=${encodeURIComponent(subj)}&body=${encodeURIComponent(body)}`;
      if (url.length < 1800) { location.href = url; return; }
      await copyText(body); location.href = `mailto:${to}?subject=${encodeURIComponent(subj)}`;
      toast('The email is long, so the text was copied. Paste it into the new message.'); return;
    }
    if (d.sent) { e.preventDefault(); const st = buildSteps(I).find(x => x.id === d.sent); if (st && !st.current) { toast('Finish the earlier step first'); return; } markEmailSent(d.sent); return; }
    if (d.unsent) { e.preventDefault(); undoEmailSent(d.unsent); return; }
    if (d.adata) { e.preventDefault(); requestAteraDataCheck(I); return; }
    if (d.welcome) { e.preventDefault(); if (!e.isTrusted) return; openWelcomeDialog(I, S.draft && S.draft.id === I.id ? S.draft.p : model(I).prof); return; }
    if (d.cpush) { e.preventDefault(); openCynetPushDialog(I, d.cpush); return; }
    if (d.ck) { e.preventDefault(); S.open['t-' + d.ck] = true; const labels = {done: 'Marked done', skipped: 'Marked N/A', todo: 'Reopened'}; act(async () => { await setChecklist(d.ck, d.item, d.v); toast(labels[d.v] || 'Updated'); }); return; }
    if (d.stat) { const id = d.stat; const st = buildSteps(I).find(x => x.id === id); if (d.v === 'partial' && !AGENT_PARTIAL_IDS[id] && !DATA_PARTIAL_IDS[id]) { toast('Only the Atera and Cynet agent checks can be partially complete'); return; } const allow = !st || st.act || d.v === 'todo' || d.v === 'skipped' || (st.state === 'partial' && (d.v === 'done' || d.v === 'partial')); if (!allow) { toast('Finish the earlier step first'); return; } setStatus(id, d.v); if (d.v === 'needs_input') { S.open['t-' + id] = true; setTimeout(() => { const n = document.getElementById('n-' + id); if (n) n.focus(); }, 600); toast('Write what is missing in the notes'); } return; }
    if (d.appr) { act(() => patchStep(d.appr, {approved: d.v === '1', approvedBy: d.v === '1' ? S.who : ''}, d.v === '1' ? 'approved' : 'approval withdrawn')); return; }
    if (d.unq) { act(() => patchStep(d.unq, {botQueue: autoRunOf(curInst()) ? 'paused' : ''}, autoRunOf(curInst()) ? 'paused auto-run' : 'taken back from Grokbot')); return; }
    if (d.pause) { act(() => patchStep(d.pause, {botQueue: 'paused'}, 'paused auto-run')); return; }
    if (d.resume) { act(() => patchStep(d.resume, {botQueue: ''}, 'resumed auto-run')); return; }
    if (d.q) {
      const M = model(I); let list = queueable(M.steps).filter(x => !x.gate || x.approved);
      if (d.q === 'one') list = M.steps.filter(s => s.id === d.step && s.act && s.bot && !AGENT_PARTIAL_IDS[s.id] && ['ready', 'failed', 'needs'].includes(s.state));
      if (d.q === 'stage') { const st = M.stages.find(s => s.id === d.stage); list = list.filter(s => st && st.steps.includes(s)); }
      act(async () => { await queueSteps(list); toast(`Queued ${list.length} step${list.length === 1 ? '' : 's'} for Grokbot`); }); return;
    }
    if (d.mrefresh) { e.preventDefault(); requestMachineRefresh(); return; }
    if (d.arch) { act(() => patchInst({archived: !I.archived}, I.archived ? 'unarchived' : 'archived')); return; }
    if (d.start) { act(async () => { await addSteps(I.id, I.track); await logEvent(I.id, '', 'started the onboarding'); }); return; }
    if (d.rm) { openRemoveDialog(I); return; }
    if (d.retry) { act(() => patchInst({atera: AT_PENDING}, 'Atera request retried')); return; }
    if (d.choice) {   // answer to a 'needs your choice' prompt: record it and send the request back to Grokbot (it never creates anything next to an exact match)
      const line = {'cust-existing': `Customer choice: existing #${d.id}${d.name ? ' (' + oneLine(d.name) + ')' : ''}`, 'cust-new': 'Customer choice: new',
        'cont-existing': `Contact choice: existing #${d.id}`, 'cont-new': 'Contact choice: new'}[d.choice];
      if (line) act(() => patchInst({atera: AT_PENDING, notes: appendNote(I.notes, line)}, 'chose: ' + line.toLowerCase())); return;
    }
  });
  document.addEventListener('input', e => {
    const el = e.target;
    if (el.closest('.addnote')) { el.dataset.dirty = 1; return; }
    const I = curInst(); if (!I || !el.closest('#setupf')) return;
    if (!S.draft || S.draft.id !== I.id) S.draft = {id: I.id, p: Object.assign({}, profileOf(I))};
    if (el.dataset.f) S.draft.p[el.dataset.f] = el.value;
    if (el.dataset.svc) { const cur = svcList(S.draft.p); const next = el.checked ? cur.concat(el.dataset.svc) : cur.filter(x => x !== el.dataset.svc); S.draft.p.services = SERVICES.filter(s => next.includes(s[0])).map(s => s[1]).join('; '); }
  });
  document.addEventListener('change', e => {
    const el = e.target, I = curInst();
    if (el && el.dataset && el.dataset.autorun && I) {
      const on = !!el.checked;
      act(() => patchInst({notes: appendNote(I.notes, 'Auto-run Grokbot steps: ' + (on ? 'on' : 'off'))}, on ? 'auto-run Grokbot steps turned on' : 'auto-run Grokbot steps turned off'));
      return;
    }
    if (el && el.dataset && el.dataset.cynetpush && I) {
      const on = !!el.checked;
      if (!policyNow().ok || cynetMasterOff()) { el.checked = !on; toast('Only @alphacis.com users and tenant guests can change this, and not while the master switch is off'); return; }
      act(() => patchInst({notes: appendNote(I.notes, 'Grokbot pushes Cynet: ' + (on ? 'on' : 'off'))}, `Grokbot pushes Cynet turned ${on ? 'On' : 'Off'} by ${S.who}`));
      return;
    }
    if (el && el.dataset && el.dataset.brand && I) {
      const b = BRANDS.includes(el.value) ? el.value : BRANDS[0];
      if (b !== brandOf(I)) act(() => patchInst({notes: appendNote(I.notes, 'Company / brand: ' + b)}, 'company / brand set to ' + b));
      return;
    }
    if (!I) return;
    if (el.dataset.f === 'type' || el.dataset.svc) { el.dispatchEvent(new Event('input', {bubbles: true})); }
    if (el.dataset.equip) { const rb = RUNBOOK[el.dataset.equip], p = Object.assign({}, profileOf(I), {['eq_' + rb.k]: el.value}); S.open['t-' + el.dataset.equip] = true; act(() => saveProfile(I, p, `${rb.what}: ${el.value || 'cleared'}`)); }
  });
  document.addEventListener('submit', e => {
    const f = e.target, I = curInst();
    if (f.id === 'setupf') { e.preventDefault();
      const p = Object.assign({}, profileOf(I), S.draft && S.draft.id === I.id ? S.draft.p : {});
      const need = [['contact', 'primary contact'], ['email', 'primary contact email'], ['machines', 'number of machines supported']];
      if (brandOf(I) !== 'Best Fit IT') need.push(['fee', 'monthly fee']);   // billing: Alpha CIS only
      const miss = need.filter(([k]) => !String(p[k] || '').trim() || (['machines', 'fee'].includes(k) && !(Number(p[k]) > 0)));
      if (miss.length) { $('#setup-err').textContent = 'Add the ' + miss.map(m => m[1]).join(' and ') + ' to confirm.'; const x = $('#f-' + miss[0][0]); if (x) x.focus(); return; }
      if (p.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(p.email)) { $('#setup-err').textContent = 'The primary contact email does not look right.'; $('#f-email').focus(); return; }
      const firstTime = !profileOf(I).confirmed; document.activeElement && document.activeElement.blur();
      act(async () => { await saveProfile(I, p, firstTime ? 'client details confirmed' : 'client details updated'); S.draft = null; if (firstTime) { S.open.setup = false; S.open['st-intake'] = true; } toast(firstTime ? 'Details confirmed' : 'Saved'); });
    }
    if (f.id === 'linkf') { e.preventDefault(); const aid = String(new FormData(f).get('aid') || '').trim();
      if (/^[0-9]+$/.test(aid)) act(() => patchInst({atera: aid, notes: appendNote(I.notes, `Linked to existing Atera customer #${aid} after the duplicate review.`)}, 'linked to Atera customer ' + aid)); }
    if (f.id === 'addf') { e.preventDefault(); const d = Object.fromEntries(new FormData(f));
      act(async () => {
        const steps = instSteps(I.id), id = 'custom-' + rid(), guide = String(d.guide || '').split('\n').map(x => x.trim()).filter(Boolean);
        await S.store.create('steps', {title: d.title.trim(), instanceId: I.id, id, sort: (steps.length ? Math.max(...steps.map(s => s.sort)) : 0) + 1,
          section: (d.section || 'Custom').trim(), group: null, tag: d.tag, auto: BOT_TAGS.includes(d.tag) ? 'now' : 'human', approvalRequired: false, approved: false,
          status: 'todo', botQueue: '', botResult: '', notes: '', custom: true, detail: {guide, method: [], inputs: [], done: '', human: ''}, updatedBy: S.who, updatedAt: nowIso()});
        await logEvent(I.id, id, 'added custom step');
      }); }
  });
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
  let notes = opts.note ? appendNote('', opts.note) : '';
  notes = appendNote(notes, 'Auto-run Grokbot steps: on');
  await S.store.create('instances', {name, id, track, atera: atera || '', notes, archived: false, createdBy: S.who, createdAt: t, updatedBy: S.who, updatedAt: t});
  if (opts.withSteps !== false) await addSteps(id, track);
  await logEvent(id, '', `created instance (${track})`);
  return id;
}

// ---------- "Similar existing clients / contacts" prompt on the + New client form ----------
function chosenCustomerId(d) { const m = String((d && d.cchoice) || '').match(/^existing:(\d+)$/); return m ? m[1] : null; }
function similarFor(d) {
  d = d || {}; const name = oneLine(d.name), domain = oneLine(d.domain), cname = oneLine(d.cname), cemail = oneLine(d.cemail).toLowerCase();
  const out = {customers: [], contacts: [], inTool: []};
  if (!S_DIR.ready) return out;
  if (name.length >= 2 || domain) out.customers = NM.rankCustomers(name, domain.toLowerCase().replace(/^https?:\/\//, '').replace(/\/.*$/, ''), S_DIR.customers, cemail);
  if (cname.length >= 3 || EMAIL_RE.test(cemail)) out.contacts = NM.rankContacts(cname, EMAIL_RE.test(cemail) ? cemail : '', S_DIR.contacts, chosenCustomerId(d));
  if (name) out.inTool = S.instances.filter(i => !i.archived && i.track === 'new-client' && NM.norm(i.name) === NM.norm(name));
  return out;
}
function formValues() { const f = $('#custf'); return f ? Object.fromEntries(new FormData(f)) : {}; }
function renderSimilar() {
  const box = $('#similar'); if (!box) return;
  const d = formValues(), sim = similarFor(d);
  const hasC = sim.customers.length > 0, strong = sim.customers.some(m => m.strong);
  let cs = (hasC && S_SIM.userC && d.cchoice) ? d.cchoice : '';   // only a click counts as the user's own choice
  if (cs && cs !== 'new' && !sim.customers.some(m => 'existing:' + m.id === cs)) cs = '';
  if (cs === 'new' && strong) cs = '';
  if (hasC && strong && !cs) cs = 'existing:' + sim.customers[0].id;   // an exact match leaves one valid answer: use the existing client
  S_SIM.cchoice = hasC ? cs : '';
  sim.contacts = similarFor(Object.assign({}, d, {cchoice: cs})).contacts;   // contacts are matched against the client that is now chosen
  const cNames = new Map(S_DIR.customers.map(c => [String(c.id), c.name]));
  let h = '';
  if (sim.inTool.length) h += `<p class="sm mute">Already in this tool: <b>${sim.inTool.map(i => esc(i.name)).join(', ')}</b>. You can still add a new onboarding for it.</p>`;
  if (!S_DIR.ready && ((d.name || '').length >= 2)) h += '<p class="sm mute">The Atera name list is not available right now. Grokbot still checks Atera for an existing client before it creates anything.</p>';
  if (hasC) {
    h += `<fieldset class="simbox"><legend>Similar existing clients in Atera</legend><span class="field-err" data-for="cchoice" hidden></span>`
      + sim.customers.map(m => `<label class="check simopt"><input type="radio" name="cchoice" value="existing:${esc(m.id)}"${cs === 'existing:' + m.id ? ' checked' : ''}> <span>Use existing client <b>${esc(m.name)}</b> (#${esc(m.id)}) <span class="sm mute">${esc(m.score)}% match · ${esc(m.why)}${m.domain ? ' · ' + esc(m.domain) : ''}</span></span></label>`).join('')
      + (strong ? '<div class="sm mute simnote">Atera already has this exact name or domain, so a second client is not created: the onboarding is added here and linked to the existing client.</div>'
        : `<label class="check simopt"><input type="radio" name="cchoice" value="new"${cs === 'new' ? ' checked' : ''}> <span>Create new client anyway <span class="sm mute">(<b>${esc(oneLine(d.name))}</b>)</span></span></label>`)
      + '</fieldset>';
  }
  const cid = chosenCustomerId({cchoice: cs});
  if (sim.contacts.length) {
    let ks = d.kchoice || ''; if (ks && ks !== 'new' && !sim.contacts.some(m => 'existing:' + m.id === ks)) ks = '';
    const same = sim.contacts.find(m => m.strong && cid && String(m.cust) === cid), sameEmail = !!same;
    if (same) ks = 'existing:' + same.id;   // that e-mail is already a contact on the chosen client: the only valid answer is to use it
    S_SIM.kchoice = ks;
    h += `<fieldset class="simbox"><legend>Similar existing contacts in Atera</legend><span class="field-err" data-for="kchoice" hidden></span>`
      + sim.contacts.map(m => `<label class="check simopt"><input type="radio" name="kchoice" value="existing:${esc(m.id)}"${ks === 'existing:' + m.id ? ' checked' : ''}> <span>Use existing contact <b>${esc(m.name)}</b> &lt;${esc(m.email)}&gt; <span class="sm mute">${esc(m.score)}% · ${esc(m.why)}${cNames.get(String(m.cust)) ? ' · at ' + esc(cNames.get(String(m.cust))) : ''}</span></span></label>`).join('')
      + (sameEmail ? '<div class="sm mute simnote">That e-mail is already a contact on this client, so a duplicate is not created.</div>'
        : `<label class="check simopt"><input type="radio" name="kchoice" value="new"${ks === 'new' ? ' checked' : ''}> <span>Create new contact <span class="sm mute">(${esc(oneLine(d.cname))} &lt;${esc(oneLine(d.cemail))}&gt;)</span></span></label>`)
      + '</fieldset>';
  } else S_SIM.kchoice = '';
  box.innerHTML = h; box.hidden = !h;
}
// New customer: records the request (name, required contact name and email, optional domain/notes). The runner creates the Atera customer later; this client never talks to Atera.
const oneLine = s => String(s || '').replace(/[\[\]\r\n]+/g, ' ').replace(/\s+/g, ' ').trim();
const EMAIL_RE = /^[^@\s]+@[^@\s]+\.[^@\s]+$/;
function clearCustErrors() {
  const form = $('#custf'); $('#custErr').textContent = '';
  if (!form) return;
  form.querySelectorAll('[aria-invalid]').forEach(el => { el.removeAttribute('aria-invalid'); el.classList.remove('invalid'); });
  form.querySelectorAll('.field-err').forEach(el => { el.textContent = ''; el.hidden = true; });
}
function setCustFieldError(name, msg) {
  const form = $('#custf'), inp = form && form.elements[name];
  if (inp && inp.setAttribute) { inp.setAttribute('aria-invalid', 'true'); inp.classList.add('invalid'); }
  const el = form && form.querySelector(`.field-err[data-for="${name}"]`);
  if (el) { el.textContent = msg; el.hidden = false; }
}
function validateCustomerForm(d) {
  clearCustErrors();
  const name = oneLine(d.name), domain = oneLine(d.domain).toLowerCase().replace(/^https?:\/\//, '').replace(/\/.*$/, '');
  const cname = oneLine(d.cname), cemail = oneLine(d.cemail).toLowerCase();
  let first = '';
  const fail = (field, msg) => { setCustFieldError(field, msg); if (!first) first = msg; const inp = $('#custf') && $('#custf').elements[field]; if (inp && inp.focus && !document.querySelector('#custf [aria-invalid="true"]:focus')) inp.focus(); return msg; };
  if (!name) return fail('name', 'Enter the customer name.');
  if (domain && !/^[a-z0-9]([a-z0-9-]*[a-z0-9])?(\.[a-z0-9]([a-z0-9-]*[a-z0-9])?)+$/.test(domain)) return fail('domain', 'The domain should look like example.com.');
  if (!cname) return fail('cname', 'Enter the main contact name.');
  if (!cemail) return fail('cemail', 'Enter the main contact email.');
  if (!EMAIL_RE.test(cemail)) return fail('cemail', 'The contact email does not look right.');
  if (!(parseInt(d.machines, 10) >= 1) || !/^\d+$/.test(String(d.machines).trim())) return fail('machines', 'Enter how many machines (endpoints) will be onboarded. It is required for every company.');
  const sim = similarFor(d);
  if (sim.customers.length && !d.cchoice) return fail('cchoice', 'Choose: use an existing client, or create a new client anyway.');
  if (sim.customers.length && d.cchoice === 'new' && sim.customers.some(m => m.strong)) return fail('cchoice', 'Atera already has a client with this exact name or domain. Use the existing client.');
  if (sim.contacts.length && !d.kchoice) return fail('kchoice', 'Choose: use the existing contact, or create a new contact.');
  return '';
}
async function createCustomerRequest(d) {
  const err = validateCustomerForm(d);
  if (err) throw new Error(err);
  const name = oneLine(d.name), domain = oneLine(d.domain).toLowerCase().replace(/^https?:\/\//, '').replace(/\/.*$/, '');
  const cname = oneLine(d.cname), cemail = oneLine(d.cemail).toLowerCase(), notes = oneLine(d.notes);
  const brand = BRANDS.includes(d.brand) ? d.brand : BRANDS[0];
  const choiceLine = (kind, v) => !v ? '' : v === 'new' ? `${kind} choice: new` : /^existing:\d+$/.test(v) ? `${kind} choice: existing #${v.split(':')[1]}` : '';
  const cc = choiceLine('Customer', d.cchoice), kc = choiceLine('Contact', d.kchoice);
  const exName = cc.startsWith('Customer choice: existing') ? ((S_DIR.customers.find(c => String(c.id) === d.cchoice.split(':')[1]) || {}).name || '') : '';
  const note = ['New customer request (pending Atera)', `Customer: ${name}`, domain && `Domain: ${domain}`, `Contact: ${cname} <${cemail}>`,
    `Machines supported: ${parseInt(d.machines, 10)}`, `Company / brand: ${brand}`, cc && (cc + (exName ? ` (${oneLine(exName)})` : '')), kc, `Requested by: ${S.email || S.who}`, notes && `Notes: ${notes}`].filter(Boolean).join('\n');
  return createInstance(name, 'new-client', AT_PENDING, {withSteps: d.start === 'on' || d.start === true, note});
}




function openCynetPushDialog(I, which) {
  const dlg = $('#cpDialog'); if (!dlg || !I) return;
  const P = cynetPushState(I);
  if (P.why) { toast(P.why); return; }
  const list = which === '*' ? P.candidates : P.candidates.filter(c => c.machine === which);
  if (!list.length) { toast('That machine is not waiting for Cynet'); return; }
  dlg.dataset.id = I.id; dlg.dataset.scope = which === '*' ? 'all' : 'device';
  $('#cpClient').textContent = I.name;
  $('#cpList').innerHTML = list.map((c, k) => `<label class="check"><input type="checkbox" data-cpdev="${esc(c.machine)}" checked> <b>${esc(c.machine)}</b> <span class="mute sm">${c.online === true ? 'online' : c.online === false ? 'offline: installs when it checks in' : ''}</span></label>`).join('');
  $('#cpErr').textContent = ''; $('#cpGo').disabled = false;
  const upd = () => { const n = dlg.querySelectorAll('[data-cpdev]:checked').length; $('#cpGo').disabled = !n; $('#cpGo').textContent = n ? `Run Cynet installer on ${n} device${n === 1 ? '' : 's'}` : 'Select a device'; };
  $('#cpList').onchange = upd; upd(); dlg.showModal();
}
function wireCynetPushDialog() {
  const dlg = $('#cpDialog'); if (!dlg) return;
  $('#cpCancel').onclick = () => dlg.close();
  $('#cpForm').onsubmit = async ev => {
    ev.preventDefault();
    const I = S.instances.find(i => i.id === dlg.dataset.id); if (!I) { dlg.close(); return; }
    const devs = [...dlg.querySelectorAll('[data-cpdev]:checked')].map(x => x.dataset.cpdev);
    if (!devs.length) { $('#cpErr').textContent = 'Select at least one device.'; return; }
    $('#cpGo').disabled = true;
    await act(async () => {
      const P = cynetPushState(I); if (P.why) throw new Error(P.why);
      const names = devs.filter(n => P.candidates.some(c => c.machine === n)); if (!names.length) throw new Error('None of those machines is waiting for Cynet any more.');
      const scope = names.length === P.candidates.length ? 'all' : 'devices';
      const d = detailObj(P.s3); d.push_request = {id: 'cp-' + Date.now().toString(36), status: 'pending', scope, devices: names, by: S.who, email: S.email, at: nowIso()};
      const v = stepView(I, P.s3);
      S.open['t-nc-3.3'] = true;
      await patchStep('nc-3.3', Object.assign({detail: d, botQueue: 'queued', notes: appendNote(P.s3.notes, `On-demand Cynet push requested by ${S.who}: ${names.join(', ')}${scope === 'all' ? ' (all not yet in Cynet)' : ''}. One-off; the toggle was not changed.`)},
        P.s3.status === 'needs_input' ? {status: 'todo'} : {}, v.gated && S.email && !P.s3.approved ? {approvedBy: S.email} : {}),
        `on-demand Cynet push requested by ${S.who} (${scope === 'all' ? 'all not yet in Cynet' : 'per device'}): ${names.join(', ')}`);
      dlg.close(); toast(`Cynet push requested for ${names.length} device${names.length === 1 ? '' : 's'}. Grokbot runs it through Atera next.`);
    });
    if (dlg.open) $('#cpGo').disabled = false;
  };
}

// ---------- Remove from tool (tool only: never Atera, QuickBooks or Cynet) ----------
function openRemoveDialog(I) {
  const dlg = $('#rmDialog'); if (!dlg || !I) return;
  dlg.dataset.id = I.id; $('#rmName').textContent = I.name; $('#rmType').value = ''; $('#rmErr').textContent = ''; $('#rmGo').disabled = true;
  dlg.showModal(); $('#rmType').focus();
}
const rmMatches = (typed, name) => String(typed || '').trim().toLowerCase() === String(name || '').trim().toLowerCase() && !!String(name || '').trim();
function wireRemoveDialog() {
  const dlg = $('#rmDialog'); if (!dlg) return;
  $('#rmType').oninput = () => { const I = S.instances.find(i => i.id === dlg.dataset.id); $('#rmGo').disabled = !(I && rmMatches($('#rmType').value, I.name)); };
  $('#rmCancel').onclick = () => dlg.close();
  $('#rmForm').onsubmit = async ev => {
    ev.preventDefault();
    const I = S.instances.find(i => i.id === dlg.dataset.id);
    if (!I || !rmMatches($('#rmType').value, I.name)) { $('#rmErr').textContent = 'Type the client name exactly to confirm.'; return; }
    $('#rmGo').disabled = true; S.busy = true;
    try {
      const counts = await S.store.removeInstance(I.id);
      dlg.close(); S.cur = null; S.draft = null; S.open = {}; location.hash = '#/'; toast(`Removed ${I.name} from the tool (${counts.steps} steps, ${counts.events} activity entries). Atera, QuickBooks and Cynet were not touched.`);
    } catch (e) { $('#rmErr').textContent = e.message || String(e); }
    finally { S.busy = false; await refresh(true); }
  };
}

// Test mode only: one example client so the page shows a run in progress. Nothing here touches SharePoint.
async function seedMock() {
  const ts0 = nowIso();   // a sample Atera name directory (test mode only; the live one is written by Grokbot's watcher)
  S.store.db.steps.push({instanceId: DIR_ID, id: 'customers', title: 'Name directory', updatedAt: ts0, notes: 'mock', detail: {v: 1, at: ts0, parts: 1, c: [
    [10, 'Carlisle Inc.', 'carlisleinc.com'], [11, 'M.E.M. LLC', 'mem-ins.example'], [12, 'Buckhead America Corp', 'buckheadamerica.example'], [13, 'Carlton Dental', ''], [14, 'Fernway', 'fernway.example'], [15, 'Best Fit IT', '']]}});
  S.store.db.steps.push({instanceId: DIR_ID, id: 'contacts-1', title: 'Name directory', updatedAt: ts0, notes: 'mock', detail: {v: 1, at: ts0, k: {
    10: [[1, 'Maya Chen', 'maya@carlisleinc.com'], [2, 'Dan Ruiz', 'dan@carlisleinc.com']], 11: [[3, 'Pat Lee', 'pat@mem-ins.example']], 12: [[4, 'Maya T. Chen', 'mchen@buckheadamerica.example']]}}});
  const id = await createInstance('Example: Brightwater Veterinary Clinic', 'new-client', '231', {note: 'New customer request (pending Atera)\nCustomer: Example: Brightwater Veterinary Clinic\nDomain: brightwatervet.example\nContact: Dr. Maya Chen <maya@brightwatervet.example>\nRequested by: test.user@alphacis.com'});
  const I = S.store.db.instances.find(i => i.id === id);
  I.notes = appendNote(I.notes, profileText({contact: 'Dr. Maya Chen', email: 'maya@brightwatervet.example', phone: '(678) 555-0137', address: '27 Lakeview Dr, Alpharetta, GA', type: 'Security + Unlimited',
    users: '12', machines: '11', fee: '1850', onb: '1200', start: '2026-12-14', term: '24 months', prov: 'TechPoint Solutions', provContact: 'Jordan Reese', provEmail: 'service@techpoint.example',
    services: 'Workstations & servers (Atera); Cynet security; Microsoft 365; Firewall', eq_fw: 'SonicWall'}));
  const set = (sid, o) => Object.assign(S.store.db.steps.find(s => s.instanceId === id && s.id === sid), {statusBy: 'Test User', statusAt: nowIso(), updatedBy: 'Test User', updatedAt: nowIso()}, o);
  ['nc-1.1', 'nc-1.2', 'nc-4.access'].forEach(s => set(s, {status: 'done'}));
  set('nc-2.1', {status: 'done', botQueue: 'completed', botResult: 'QuickBooks customer #1204 created (no duplicate found).', updatedBy: 'Grokbot'});
  set('nc-1.3', {status: 'done', botQueue: 'completed', botResult: 'Atera customer #231 created: rank GOLD, contract MSP [Security + Unlimited], default SLA and threshold profile.', updatedBy: 'Grokbot'});
  set('nc-1.4', {status: 'done', botQueue: 'completed', botResult: 'Install link: https://alphacis.servicedesk.atera.com/GetAgent/Msi/?customerId=231', updatedBy: 'Grokbot'});
  set('nc-2.invoice', {botQueue: 'queued', approvedBy: 'test.user@alphacis.com'});
  const sampleMachines = {
    checked_at: '2026-12-03T16:10:00Z',
    machines: [
      {machine: 'BW-FRONTDESK', atera: true, cynet: true, online: true, last_seen: '2026-12-03T16:05:00Z', missing: ''},
      {machine: 'BW-DRMAYA', atera: true, cynet: true, online: true, last_seen: '2026-12-03T16:02:00Z', missing: ''},
      {machine: 'BW-SERVER01', atera: true, cynet: false, online: true, last_seen: '2026-12-03T15:58:00Z', missing: 'cynet'},
      {machine: 'BW-LAB-PC', atera: true, cynet: false, online: false, last_seen: '2026-12-02T18:40:00Z', missing: 'cynet'},
      {machine: 'BW-OLD-LAPTOP', atera: false, cynet: true, online: false, last_seen: '2026-12-03T11:12:00Z', missing: 'atera'}
    ]
  };
  set('nc-4.2', {status: 'partial', botQueue: 'completed', botResult: 'Atera 4/11', detail: sampleMachines, updatedBy: 'Grokbot'});
  set('nc-3.agents', {status: 'partial', botQueue: 'completed', botResult: 'Cynet 3/11', detail: sampleMachines, updatedBy: 'Grokbot'});
  ['nc-5.2', 'nc-5.voip'].forEach(s => set(s, {status: 'skipped', notes: appendNote('', AUTO_SKIP)}));
  const shot = new URLSearchParams(location.search).get('shot');
  if (shot === 'checklist') {
    set('nc-4.access', {status: 'todo', detail: {checklist: {'readout-firewall': 'done', 'intake-hipaa': 'skipped'}}});
    S.open['st-intake'] = true;
    S.open['t-nc-4.access'] = true;
    history.replaceState(null, '', location.pathname + location.search + '#' + id);
  }
  if (shot === 'machines') {
    set('nc-4.2', {status: 'partial', botQueue: 'completed', botResult: 'Atera 4/11', detail: sampleMachines, updatedBy: 'Grokbot'});
    set('nc-3.agents', {status: 'partial', botQueue: 'completed', botResult: 'Cynet 3/11', detail: sampleMachines, updatedBy: 'Grokbot'});
    S.open['st-rollout'] = true;
    S.open['t-nc-4.2'] = true;
    history.replaceState(null, '', location.pathname + location.search + '#' + id);
  }
  if (shot === 'atera-data') {
    ['nc-1.1', 'nc-1.2', 'nc-4.access', 'nc-2.1', 'nc-1.3', 'nc-1.4', 'nc-3.handoff'].forEach(s => set(s, {status: 'done'}));
    set('nc-3.6', {status: 'in_progress'});
    set('nc-3.data', {status: 'partial', botQueue: 'completed', botResult: 'Atera data 5/7 (1 N/A)', updatedBy: 'Grokbot',
      detail: {checklist: {contacts: 'done', attachments: 'done', 'pw-m365': 'done', 'pw-firewall': 'done', 'pw-wifi': 'skipped'},
        data_check: {checked_at: '2026-12-11T14:40:00Z', by: 'Grok Bot', passwords: {entries_seen: 4, matched: {'pw-m365': 1, 'pw-firewall': 1}, unmatched: 2}, contacts: {total: 3, primary: 1, main_contact: 'primary', checked_at: '2026-12-11T14:00:00Z'}, attachments: {count: 2, checked_at: '2026-12-11T14:40:00Z'}}}});
    S.store.db.instances[0].notes = (S.store.db.instances[0].notes || '').split('\n').filter(l => !/^(Contact|Primary contact|Primary contact email):/.test(l)).join('\n') + '\n[2026-12-11T14:00:00Z Grok Bot] Main contact from Atera (hourly check; read-only, nothing was created in Atera)\nContact: Dana Whitfield <dana@brightwater.example>\nPicked from 3 Atera contact(s): marked as the contact person in Atera.';
    S.open['st-accounts'] = true; S.open['t-nc-3.data'] = true;
    history.replaceState(null, '', location.pathname + location.search + '#' + id);
  }
  if (shot === 'cynet-push') {
    ['nc-1.1', 'nc-1.2', 'nc-4.access', 'nc-2.1', 'nc-1.3', 'nc-1.4'].forEach(s => set(s, {status: 'done'}));
    set('nc-3.1', {status: 'done', botQueue: 'completed', botResult: 'Group #71; install script ready', updatedBy: 'Grokbot'});
    set('nc-3.agents', {status: 'partial', botQueue: 'completed', botResult: 'Cynet 3/11', detail: sampleMachines, updatedBy: 'Grokbot'});
    set('nc-3.3', {status: 'todo', detail: {cynet_script_ready: true, checklist_items: sampleMachines.machines.filter(m => m.atera).map(m => ({id: cpItemId(m.machine), label: m.machine, group: 'Atera machines (install Cynet by hand, then tick)', na_hint: 'N/A if this machine is retired or does not need Cynet'})),
      checklist: {[cpItemId('BW-FRONTDESK')]: 'done', [cpItemId('BW-DRMAYA')]: 'done'}, pushed: {'BW-LAB-PC': '2026-12-09T14:02:00Z'}}, updatedBy: 'Grokbot'});
    S.open['st-cynet'] = true; S.open['t-nc-3.3'] = true;
    history.replaceState(null, '', location.pathname + location.search + '#' + id);
  }
  if (shot === 'cynet-na') {
    I.notes = appendNote(I.notes, profileText({contact: 'Dr. Maya Chen', email: 'maya@brightwatervet.example', type: 'Security + Unlimited',
      users: '12', machines: '11', fee: '1850', onb: '1200', start: '2026-12-14', term: '24 months',
      services: 'Workstations & servers (Atera); Cynet security; Firewall'}));
    ['nc-1.1', 'nc-1.2', 'nc-4.access', 'nc-2.1', 'nc-1.3', 'nc-1.4', 'nc-3.handoff', 'nc-3.6', 'nc-2.invoice', 'nc-2.5', 'nc-4.1'].forEach(s => set(s, {status: 'done'}));
    set('nc-4.2', {status: 'partial', botQueue: 'completed', botResult: 'Atera 1/11', updatedBy: 'Grokbot'});
    set('nc-3.1', {status: 'done', botQueue: 'completed', botResult: 'Cynet group created in AlphaCIS Clients.', updatedBy: 'Grokbot'});
    set('nc-3.2', {status: 'skipped', notes: appendNote('', AUTO_SKIP)});
    set('nc-3.3', {status: 'todo', botQueue: 'queued'});
    S.open['st-cynet'] = true;
    S.open['t-nc-3.2'] = true;
    history.replaceState(null, '', location.pathname + location.search + '#' + id);
  }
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
    <p class="note">Test mode (?mock=1) is available only on localhost, or if <code>allowMock</code> is enabled in <code>config.js</code>. It uses fictional sample data and never talks to SharePoint.</p>`);
  setSync('not configured');
}
async function startApp() {
  showApp();
  $('#trackSel').innerHTML = Object.entries(S.catalog.tracks).map(([k, v]) => `<option value="${k}">${esc(v.title)} (${v.steps.length} steps)</option>`).join('');
  $('#addCancel').onclick = () => $('#addDialog').close();
  $('#custCancel').onclick = () => $('#custDialog').close();
  let simTimer = null;
  $('#custf').addEventListener('input', ev => { const t = ev.target; if (t && t.type === 'radio') { if (t.name === 'cchoice') S_SIM.userC = true; renderSimilar(); return; } clearTimeout(simTimer); simTimer = setTimeout(renderSimilar, 150); });
  $('#custf').addEventListener('change', ev => { if (ev.target && ev.target.type === 'radio') renderSimilar(); });
  $('#custf').onsubmit = ev => { ev.preventDefault(); const form = ev.target, d = Object.fromEntries(new FormData(form));
    const err = validateCustomerForm(d); if (err) { $('#custErr').textContent = err; return; }
    $('#custbtn').disabled = true; $('#custErr').textContent = '';
    S.busy = true;
    createCustomerRequest(d).then(async id => { S.tog.clear(); S.cur = id; location.hash = id; S.events = []; form.reset(); S_SIM = {cchoice: '', kchoice: '', userC: false}; renderSimilar(); clearCustErrors(); $('#custDialog').close(); banner(''); })
      .catch(e => { $('#custErr').textContent = e.message; })
      .finally(async () => { S.busy = false; $('#custbtn').disabled = false; await refresh(true); }); };
  $('#newf').onsubmit = ev => { ev.preventDefault(); const d = Object.fromEntries(new FormData(ev.target)); $('#createbtn').disabled = true;
    act(async () => { const id = await createInstance(d.name.trim(), d.track, (d.atera || '').trim()); S.tog.clear(); S.cur = id; location.hash = id; S.events = [];
      ev.target.reset(); $('#addDialog').close(); }).finally(() => $('#createbtn').disabled = false); };
  showAdmin(!!S.siteOwner);
  await refresh(true);
  clearInterval(S.timer);
  S.timer = setInterval(refresh, Math.max(30, Math.min(60, CFG.refreshSeconds || 45)) * 1000);
  startPresenceHeartbeat();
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
  try { S.catalog = await (await fetch('catalog.json?v=20261216e', {cache: 'no-store'})).json(); }
  catch (e) { screen('<h2>Could not load catalog.json</h2><p>' + esc(e.message) + '</p>'); return; }
  try { const r = await fetch('catalog-legacy.json?v=20261216e', {cache: 'no-store'}); S.legacy = r.ok ? await r.json() : null; } catch { S.legacy = null; }   // old 39-step definitions, for existing onboardings
  wireAdmin(); wireEvents(); wireRemoveDialog(); wireCynetPushDialog(); wireWelcomeDialog();
  if (MOCK) {
    $('#mode').textContent = 'TEST MODE · in memory · nothing is saved'; $('#mode').classList.remove('hide');
    S.store = new MockStore(); S.who = 'Test User'; S.email = new URLSearchParams(location.search).get('as') || 'test.user@alphacis.com'; $('#user').textContent = S.who;
    await seedMock();
    return startApp();
  }
  if (!configured()) return notConfigured();
  if (!mockAllowed() && (new URLSearchParams(location.search).get('mock') === '1' || window.ONB_FORCE_MOCK === true)) {
    banner('Test mode is turned off on this site. Sign in with your Alpha CIS account.', false);
  }
  if (!window.msal) { screen('<h2>Sign-in library failed to load</h2><p>Check your network or ad blocker and reload.</p>'); return; }
  try { await Auth.init(); }
  catch (e) { screen('<h2>Sign-in error</h2><p>' + esc(e.message) + '</p><p><a href="./">Try again</a></p>'); return; }
  if (Auth.denied) {
    screen(`<h2>Access denied</h2><p>${esc(Auth.denied.why)}</p>
      <p>Sign out, then sign in with your @alphacis.com account or a guest account invited to the Alpha CIS tenant.</p>
      <button class="pri" id="deniedout">Sign out</button>`);
    $('#deniedout').onclick = () => Auth.logout();
    $('#signout').classList.remove('hide'); $('#signout').onclick = () => Auth.logout();
    setSync('access denied'); return;
  }
  if (!Auth.account) {
    screen(`<h2>Sign in</h2><p>Sign in with your Alpha CIS Microsoft 365 account to see and update onboarding progress.</p>
      <p class="note">Only @alphacis.com accounts and guests invited to the Alpha CIS tenant can use this app. Client data is not shown until you sign in.</p>
      <button class="pri" id="signin">Sign in with Microsoft</button>`);
    $('#signin').onclick = () => Auth.login(); setSync('signed out'); return;
  }
  S.who = Auth.name(); S.email = (Auth.account && Auth.account.username) || ''; $('#user').textContent = S.who;
  $('#signout').classList.remove('hide'); $('#signout').onclick = () => Auth.logout();
  S.store = new GraphStore(Auth);
  try {
    const missing = await S.store.resolveLists();
    const owner = await S.store.isSiteOwner();
    S.siteOwner = owner; S.store.isOwner = owner;
    const state = listsAccessState(S.store.listAccess, owner, listsKnownConfigured());
    if (!missing.length && S.store.missingCols.length) {
      if (!owner) {
        showAdmin(false);
        screen(`<h2>You don't have access yet</h2><p>${esc(LISTS_NO_ACCESS)}</p>`);
        setSync('no list access'); return;
      }
      showAdmin(true);
      screen(`<h2>SharePoint columns missing</h2><p>Not found: <b>${S.store.missingCols.map(esc).join(', ')}</b>.</p>
        <p>Click <b>Admin → Create lists</b> (top right) to add the missing columns. It will not create duplicate lists.</p>`);
      $('#admin').classList.remove('hide'); return;
    }
    if (missing.length) {
      if (state === 'missing-create') {
        showAdmin(true);
        screen(`<h2>SharePoint lists not found</h2><p>Missing on the site: <b>${missing.map(k => esc(CFG.lists[k])).join(', ')}</b>.</p>
          <p>You appear to be a site owner. Click <b>Admin → Create lists</b> (top right) once. It will not create a list that already exists.</p>`);
        $('#admin').classList.remove('hide'); return;
      }
      showAdmin(false);
      let html = `<h2>You don't have access yet</h2><p>${esc(LISTS_NO_ACCESS)}</p>`;
      if (state === 'missing-confirm' && owner) {
        html += `<details class="note" style="margin-top:16px"><summary>I am a site owner and I know the lists were deleted</summary>
          <p>The app already has the list IDs for this site. Only continue if you are sure those lists no longer exist. Creating lists that still exist is blocked.</p>
          <label class="check"><input type="checkbox" id="confirmMissing"> I know the lists are missing</label>
          <p><button type="button" class="pri" id="forceCreate" disabled>Create lists</button></p>
          <pre id="forceCreateLog" class="res hide"></pre></details>`;
      }
      screen(html);
      const box = $('#confirmMissing'), btn = $('#forceCreate');
      if (box && btn) {
        box.onchange = () => { btn.disabled = !box.checked; };
        btn.onclick = async () => {
          if (!box.checked) return;
          const out = $('#forceCreateLog'); out.classList.remove('hide'); out.textContent = '';
          const log = s => { out.textContent += s + '\n'; };
          btn.disabled = true;
          try { await S.store.ensureLists(log); log('Done.'); await boot(); }
          catch (e) { log('Error: ' + e.message + (e.status === 403 ? '\nYou need to be a site owner, and Sites.Manage.All must be consented.' : '')); btn.disabled = false; }
        };
      }
      setSync('no list access'); return;
    }
  } catch (e) {
    if (isRecoverableAuthError(e)) { await Auth.relogin(); return; }
    screen(`<h2>Can't reach the SharePoint site</h2><p>${esc(e.message)}</p><p class="note">Check <code>siteHostname</code> / <code>sitePath</code> in config.js and that you have access to the site.</p>`); return;
  }
  return startApp();
}
window.addEventListener('hashchange', () => { if (S.store) { S.events = []; refresh(true); tickPresence(); } });
boot();
