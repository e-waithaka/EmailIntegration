/* Dataverse Web API client + CRM business logic. Works in the browser and in Node (for tests). */
(function (root) {
  'use strict';

  const state = {
    orgUrl: '', api: 'v9.2', getToken: null, fetchImpl: null,
    // Where the "following this conversation" marker lives. Default = the standard Email "Sub-Category" column,
    // so no customisation is needed. Point it at your own Two Options column if you prefer (value: true).
    follow: { field: 'subcategory', value: 'Follow conversation' }
  };

  // Entity metadata: entity set, primary id, display column. Regarding / customer binds use the
  // single-valued navigation property names regardingobjectid_<entity>_email|task and customerid_<entity>.
  const ENT = {
    contact:     { set: 'contacts',      id: 'contactid',     name: 'fullname', label: 'Contact' },
    account:     { set: 'accounts',      id: 'accountid',     name: 'name',     label: 'Account' },
    opportunity: { set: 'opportunities', id: 'opportunityid', name: 'name',     label: 'Opportunity' },
    incident:    { set: 'incidents',     id: 'incidentid',    name: 'title',    label: 'Case' },
    systemuser:  { set: 'systemusers',   id: 'systemuserid',  name: 'fullname', label: 'User' },
    email:       { set: 'emails',        id: 'activityid',    name: 'subject',  label: 'Email' },
    task:        { set: 'tasks',         id: 'activityid',    name: 'subject',  label: 'Task' }
  };
  const REGARDING_OK = ['contact', 'account', 'opportunity', 'incident'];

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const q = (s) => String(s).replace(/'/g, "''");            // OData string literal escape
  const lc = (s) => String(s || '').trim().toLowerCase();
  const stripBraces = (g) => String(g || '').replace(/[{}]/g, '');
  // What we store in email.messageid: always <bracketed>, max 100 chars. Older rows may hold the bare form,
  // so lookups try both forms.
  const bare = (s) => String(s || '').trim().replace(/^<+/, '').replace(/>+$/, '');
  const msgId = (s) => { const b = bare(s); return b ? ('<' + b + '>').slice(0, 100) : ''; };
  const idVariants = (s) => { const b = bare(s); return b ? [...new Set([msgId(s), b.slice(0, 100)])] : []; };
  const chunk = (a, n) => { const o = []; for (let i = 0; i < a.length; i += n) o.push(a.slice(i, i + n)); return o; };

  function init(o) {
    state.orgUrl = String(o.orgUrl || '').replace(/\/+$/, '');
    state.api = o.apiVersion || 'v9.2';
    state.getToken = o.getToken;
    state.fetchImpl = o.fetchImpl || (typeof fetch !== 'undefined' ? fetch.bind(root) : null);
    if (o.follow) state.follow = Object.assign({}, state.follow, o.follow);
  }

  const base = () => `${state.orgUrl}/api/data/${state.api}`;

  async function toError(res) {
    let msg = `${res.status} ${res.statusText || ''}`.trim();
    try {
      const j = await res.json();
      if (j && j.error && j.error.message) msg = j.error.message;
    } catch (e) { /* ignore */ }
    const err = new Error(msg);
    err.status = res.status;
    return err;
  }

  async function request(method, path, body, prefer) {
    let attempt = 0;
    let refreshed = false;
    for (;;) {
      const token = await state.getToken(refreshed);
      const headers = {
        Authorization: 'Bearer ' + token,
        'OData-MaxVersion': '4.0',
        'OData-Version': '4.0',
        Accept: 'application/json'
      };
      if (body !== undefined) headers['Content-Type'] = 'application/json; charset=utf-8';
      if (prefer) headers.Prefer = prefer;
      const res = await state.fetchImpl(base() + path, {
        method, headers, body: body !== undefined ? JSON.stringify(body) : undefined
      });
      if (res.status === 401 && !refreshed) { refreshed = true; continue; }
      if ((res.status === 429 || res.status === 503) && attempt < 3) {
        const ra = Number(res.headers && res.headers.get && res.headers.get('Retry-After')) || Math.pow(2, attempt);
        await sleep(ra * 1000);
        attempt++;
        continue;
      }
      if (!res.ok) throw await toError(res);
      if (res.status === 204) return null;
      return res.json();
    }
  }

  const get = (path, prefer) => request('GET', path, undefined, prefer);
  const patch = (path, body) => request('PATCH', path, body);

  async function create(entity, payload) {
    const e = ENT[entity];
    const r = await request('POST', `/${e.set}?$select=${e.id}`, payload, 'return=representation');
    return stripBraces(r[e.id]);
  }

  // ---- Lookup ------------------------------------------------------------------------------
  const orFilter = (cols, addrs) =>
    addrs.map((a) => '(' + cols.map((c) => `${c} eq '${q(a)}'`).join(' or ') + ')').join(' or ');

  async function whoAmI() {
    const r = await get('/WhoAmI');
    return { userId: stripBraces(r.UserId), orgId: stripBraces(r.OrganizationId) };
  }

  /** Resolve e-mail addresses to Contact > Account > User. Returns { addrLower: match } */
  async function findParticipants(addresses) {
    const addrs = [...new Set(addresses.map(lc).filter(Boolean))];
    const out = {};
    if (!addrs.length) return out;
    const defs = [
      ['contact',    (c) => `/contacts?$select=contactid,fullname,emailaddress1,emailaddress2,jobtitle,_parentcustomerid_value&$filter=statecode eq 0 and (${orFilter(['emailaddress1', 'emailaddress2'], c)})&$top=50`, ['emailaddress1', 'emailaddress2']],
      ['account',    (c) => `/accounts?$select=accountid,name,emailaddress1&$filter=statecode eq 0 and (${orFilter(['emailaddress1'], c)})&$top=50`, ['emailaddress1']],
      ['systemuser', (c) => `/systemusers?$select=systemuserid,fullname,internalemailaddress&$filter=${orFilter(['internalemailaddress'], c)}&$top=50`, ['internalemailaddress']]
    ];
    const chunks = chunk(addrs, 20);
    const perType = await Promise.all(defs.map(async ([, path]) => {
      const rs = await Promise.all(chunks.map((c) => get(path(c)).catch(() => ({ value: [] }))));
      return rs.flatMap((r) => r.value || []);
    }));
    // Priority order == defs order; first hit for an address wins.
    defs.forEach(([type, , cols], i) => {
      perType[i].forEach((row) => {
        cols.forEach((c) => {
          const a = lc(row[c]);
          if (a && addrs.includes(a) && !out[a]) {
            out[a] = {
              type, id: stripBraces(row[ENT[type].id]), name: row[ENT[type].name] || a,
              extra: row.jobtitle || '',
              accountId: row._parentcustomerid_value ? stripBraces(row._parentcustomerid_value) : null
            };
          }
        });
      });
    });
    return out;
  }

  async function searchRecords(type, text) {
    const e = ENT[type];
    const t = q(String(text || '').trim());
    if (!t) return [];
    let filter = `contains(${e.name},'${t}')`;
    if (type === 'opportunity' || type === 'incident') filter += ' and statecode eq 0';
    const r = await get(`/${e.set}?$select=${e.id},${e.name}&$filter=${filter}&$orderby=modifiedon desc&$top=10`);
    return (r.value || []).map((row) => ({ type, id: stripBraces(row[e.id]), name: row[e.name] }));
  }

  /**
   * Which of these internet Message-IDs are already tracked as Email activities?
   * Returns [{ id, messageId, subject, followed, regarding:{type,id,name}|null }]
   */
  async function findTrackedByMessageIds(ids) {
    const uniq = [...new Set((ids || []).map(msgId).filter(Boolean))];
    if (!uniq.length) return [];
    const f = state.follow.field;
    const prefer = 'odata.include-annotations="Microsoft.Dynamics.CRM.lookuplogicalname,OData.Community.Display.V1.FormattedValue"';
    const pages = await Promise.all(chunk(uniq, 8).map((c) =>
      get(`/emails?$select=activityid,messageid,subject,${f},_regardingobjectid_value&$filter=${c.flatMap(idVariants).map((i) => `messageid eq '${q(i)}'`).join(' or ')}&$top=100`, prefer)));
    return pages.flatMap((p) => p.value || []).map((r) => {
      const type = r['_regardingobjectid_value@Microsoft.Dynamics.CRM.lookuplogicalname'];
      return {
        id: stripBraces(r.activityid), messageId: msgId(r.messageid), subject: r.subject,
        followed: r[f] === state.follow.value,
        regarding: r._regardingobjectid_value && REGARDING_OK.includes(type)
          ? { type, id: stripBraces(r._regardingobjectid_value), name: r['_regardingobjectid_value@OData.Community.Display.V1.FormattedValue'] || ENT[type].label }
          : null
      };
    });
  }

  // ---- Create / update ---------------------------------------------------------------------
  const bindTo = (type, id) => `/${ENT[type].set}(${id})`;

  function splitName(displayName, address) {
    let n = String(displayName || '').trim();
    let derived = false;
    if (!n || n.includes('@')) { n = String(address || '').split('@')[0].replace(/[._-]+/g, ' '); derived = true; }
    n = n.replace(/\s+/g, ' ').trim();
    const fix = (x) => (derived ? titleCase(x) : x);      // only re-case names we guessed from the address
    if (n.includes(',')) { const [l, f] = n.split(',').map((s) => s.trim()); return { first: fix(f || ''), last: fix(l || n) }; }
    const parts = n.split(' ');
    if (parts.length === 1) return { first: '', last: fix(parts[0]) };
    return { first: fix(parts.slice(0, -1).join(' ')), last: fix(parts[parts.length - 1]) };
  }
  const titleCase = (s) => s.replace(/\b([a-z])/g, (m) => m.toUpperCase());

  async function createContact(displayName, address, accountId) {
    const n = splitName(displayName, address);
    const body = { firstname: n.first, lastname: n.last || address, emailaddress1: address };
    if (accountId) body['parentcustomerid_account@odata.bind'] = bindTo('account', accountId);
    return create('contact', body);
  }

  /**
   * Track an Outlook message as a completed Email activity.
   * msg: { subject, bodyHtml, messageId, isOutgoing, date, from:{address,name}, to:[], cc:[] }
   * matches: output of findParticipants. regarding: {type,id}|null
   * opts.follow: also mark the e-mail as "following this conversation"
   * opts.attachments: [{ name, mimeType, base64 }]. Uploaded while the e-mail is still open (before it is
   *   closed as Received/Sent): Dynamics will not accept attachments on a completed e-mail.
   * Returns { id, attached:[names], failed:[{name,error}] }
   */
  async function trackEmailFull(msg, matches, regarding, opts) {
    matches = matches || {};
    const parties = [];
    const add = (p, mask) => {
      const m = matches[lc(p.address)];
      const party = { participationtypemask: mask, addressused: p.address };
      if (m) party[`partyid_${m.type}@odata.bind`] = bindTo(m.type, m.id);
      parties.push(party);
    };
    if (msg.from) add(msg.from, 1);
    (msg.to || []).forEach((p) => add(p, 2));
    (msg.cc || []).forEach((p) => add(p, 3));

    const payload = {
      subject: String(msg.subject || '(no subject)').slice(0, 200),
      description: String(msg.bodyHtml || '').slice(0, 900000),
      directioncode: !!msg.isOutgoing,
      messageid: msgId(msg.messageId) || undefined,
      email_activity_parties: parties
    };
    if (msg.date) payload.overriddencreatedon = new Date(msg.date).toISOString();
    if (regarding && REGARDING_OK.includes(regarding.type)) payload[`regardingobjectid_${regarding.type}_email@odata.bind`] = bindTo(regarding.type, regarding.id);
    if (opts && opts.follow) payload[state.follow.field] = state.follow.value;

    const id = await create('email', payload);
    const attached = [];
    const failed = [];
    for (const a of (opts && opts.attachments) || []) {
      try { await addAttachment(id, a); attached.push(a.name); }
      catch (e) { failed.push({ name: a.name, error: e.message }); }
    }
    // Close it out so it shows as Received / Sent rather than an editable draft.
    await patch(`/emails(${id})`, { statecode: 1, statuscode: msg.isOutgoing ? 3 : 4 });
    return { id, attached, failed };
  }
  const trackEmail = async (msg, matches, regarding, opts) => (await trackEmailFull(msg, matches, regarding, opts)).id;

  /** Turn the "following this conversation" marker on or off for an already-tracked e-mail. */
  async function setFollow(emailId, on) {
    try {
      await patch(`/emails(${emailId})`, { [state.follow.field]: on ? state.follow.value : null });
    } catch (e) {
      e.message = `Could not update the follow marker on the tracked e-mail (${e.message}). If Dynamics blocks edits to completed e-mails, use a custom Two Options column for the marker.`;
      throw e;
    }
  }

  async function addAttachment(emailId, att) {
    return request('POST', '/activitymimeattachments', {
      subject: att.name, filename: att.name, mimetype: att.mimeType || 'application/octet-stream',
      body: att.base64, objecttypecode: 'email',
      'objectid_activitypointer@odata.bind': `/emails(${emailId})`
    });
  }

  async function createTask(subject, dueDate, description, regarding) {
    const p = { subject: String(subject).slice(0, 200), description: description || '', scheduledend: new Date(dueDate).toISOString() };
    if (regarding && REGARDING_OK.includes(regarding.type)) p[`regardingobjectid_${regarding.type}_task@odata.bind`] = bindTo(regarding.type, regarding.id);
    return create('task', p);
  }

  async function createCase(title, description, customer) {
    if (!customer || !['contact', 'account'].includes(customer.type)) throw new Error('A case needs a Contact or Account as customer.');
    return create('incident', {
      title: String(title).slice(0, 200), description: String(description || '').slice(0, 20000),
      [`customerid_${customer.type}@odata.bind`]: bindTo(customer.type, customer.id)
    });
  }

  function recordUrl(type, id) {
    return `${state.orgUrl}/main.aspx?etn=${type}&pagetype=entityrecord&id=${id}`;
  }

  const api = {
    init, ENT, q, msgId, chunk, splitName, whoAmI, findParticipants, searchRecords, findTrackedByMessageIds,
    createContact, trackEmail, trackEmailFull, setFollow, addAttachment, createTask, createCase, recordUrl, _request: request
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Dv = api;
})(typeof window !== 'undefined' ? window : globalThis);
