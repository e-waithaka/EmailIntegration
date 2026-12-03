/* Dataverse Web API client + CRM business logic. Works in the browser and in Node (for tests). */
(function (root) {
  'use strict';

  const state = { orgUrl: '', api: 'v9.2', getToken: null, fetchImpl: null };

  // Entity metadata: entity set, primary id, display column, and the single-valued
  // navigation property used to bind "regarding" on email/task (verify in $metadata if your org differs).
  const ENT = {
    contact:     { set: 'contacts',      id: 'contactid',     name: 'fullname', label: 'Contact' },
    lead:        { set: 'leads',         id: 'leadid',        name: 'fullname', label: 'Lead' },
    account:     { set: 'accounts',      id: 'accountid',     name: 'name',     label: 'Account' },
    opportunity: { set: 'opportunities', id: 'opportunityid', name: 'name',     label: 'Opportunity' },
    incident:    { set: 'incidents',     id: 'incidentid',    name: 'title',    label: 'Case' },
    systemuser:  { set: 'systemusers',   id: 'systemuserid',  name: 'fullname', label: 'User' }
  };

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const q = (s) => String(s).replace(/'/g, "''");            // OData string literal escape
  const lc = (s) => String(s || '').trim().toLowerCase();
  const stripBraces = (g) => String(g || '').replace(/[{}]/g, '');

  function init(o) {
    state.orgUrl = String(o.orgUrl || '').replace(/\/+$/, '');
    state.api = o.apiVersion || 'v9.2';
    state.getToken = o.getToken;
    state.fetchImpl = o.fetchImpl || (typeof fetch !== 'undefined' ? fetch.bind(root) : null);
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

  const get = (path) => request('GET', path);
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

  /** Resolve e-mail addresses to Contact > Lead > Account > User. Returns { addrLower: match } */
  async function findParticipants(addresses) {
    const addrs = [...new Set(addresses.map(lc).filter(Boolean))].slice(0, 25);
    const out = {};
    if (!addrs.length) return out;
    const jobs = [
      ['contact',    `/contacts?$select=contactid,fullname,emailaddress1,emailaddress2,jobtitle,_parentcustomerid_value&$filter=statecode eq 0 and (${orFilter(['emailaddress1', 'emailaddress2'], addrs)})&$top=50`, ['emailaddress1', 'emailaddress2']],
      ['lead',       `/leads?$select=leadid,fullname,emailaddress1,companyname&$filter=statecode eq 0 and (${orFilter(['emailaddress1'], addrs)})&$top=50`, ['emailaddress1']],
      ['account',    `/accounts?$select=accountid,name,emailaddress1&$filter=statecode eq 0 and (${orFilter(['emailaddress1'], addrs)})&$top=50`, ['emailaddress1']],
      ['systemuser', `/systemusers?$select=systemuserid,fullname,internalemailaddress&$filter=${orFilter(['internalemailaddress'], addrs)}&$top=50`, ['internalemailaddress']]
    ];
    const results = await Promise.all(jobs.map(([, path]) => get(path).catch((e) => ({ value: [], _err: e }))));
    // Priority order == jobs order; first hit for an address wins.
    jobs.forEach(([type, , cols], i) => {
      (results[i].value || []).forEach((row) => {
        cols.forEach((c) => {
          const a = lc(row[c]);
          if (a && addrs.includes(a) && !out[a]) {
            out[a] = {
              type, id: stripBraces(row[ENT[type].id]), name: row[ENT[type].name] || a,
              extra: row.jobtitle || row.companyname || '',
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

  async function findTrackedEmail(messageId) {
    if (!messageId) return null;
    const r = await get(`/emails?$select=activityid,subject&$filter=messageid eq '${q(messageId)}'&$top=1`);
    const row = (r.value || [])[0];
    return row ? { id: stripBraces(row.activityid), subject: row.subject } : null;
  }

  // ---- Create ------------------------------------------------------------------------------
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

  async function createLead(displayName, address, subject) {
    const n = splitName(displayName, address);
    return create('lead', {
      firstname: n.first, lastname: n.last || address, emailaddress1: address,
      subject: subject ? String(subject).slice(0, 300) : undefined,
      leadsourcecode: 8 // "Other" (default option set value); adjust to your org if customised
    });
  }

  /**
   * Track an Outlook message as a completed Email activity.
   * msg: { subject, bodyHtml, messageId, isOutgoing, date, from:{address,name}, to:[], cc:[] }
   * matches: output of findParticipants. regarding: {type,id}|null
   */
  async function trackEmail(msg, matches, regarding) {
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
      messageid: msg.messageId ? String(msg.messageId).slice(0, 100) : undefined,
      email_activity_parties: parties
    };
    if (msg.date) payload.overriddencreatedon = new Date(msg.date).toISOString();
    if (regarding) payload[`regardingobjectid_${regarding.type}_email@odata.bind`] = bindTo(regarding.type, regarding.id);

    const id = await create('email', Object.assign({}, payload));
    // Close it out so it shows as Received / Sent rather than an editable draft.
    await patch(`/emails(${id})`, { statecode: 1, statuscode: msg.isOutgoing ? 3 : 4 });
    return id;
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
    if (regarding) p[`regardingobjectid_${regarding.type}_task@odata.bind`] = bindTo(regarding.type, regarding.id);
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
    const etn = { incident: 'incident', systemuser: 'systemuser' }[type] || type;
    return `${state.orgUrl}/main.aspx?etn=${etn}&pagetype=entityrecord&id=${id}`;
  }

  // 'task' and 'email' are created via entity sets too
  ENT.email = { set: 'emails', id: 'activityid', name: 'subject', label: 'Email' };
  ENT.task = { set: 'tasks', id: 'activityid', name: 'subject', label: 'Task' };

  const api = {
    init, ENT, q, splitName, whoAmI, findParticipants, searchRecords, findTrackedEmail,
    createContact, createLead, trackEmail, addAttachment, createTask, createCase, recordUrl, _request: request
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Dv = api;
})(typeof window !== 'undefined' ? window : globalThis);
