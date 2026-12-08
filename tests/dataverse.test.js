const test = require('node:test');
const assert = require('node:assert');
const Dv = require('../src/dataverse.js');

function fakeFetch(routes, log) {
  return async (url, opts) => {
    log.push({ url, method: opts.method, body: opts.body ? JSON.parse(opts.body) : undefined, headers: opts.headers });
    for (const [re, resp] of routes) {
      if (re.test(opts.method + ' ' + url)) {
        const r = typeof resp === 'function' ? resp(url, opts) : resp;
        return { ok: (r.status || 200) < 400, status: r.status || 200, statusText: '', headers: { get: () => null }, json: async () => r.json };
      }
    }
    return { ok: false, status: 404, statusText: 'nf', headers: { get: () => null }, json: async () => ({ error: { message: 'no route ' + url } }) };
  };
}
const init = (routes, log) => Dv.init({ orgUrl: 'https://o.crm.dynamics.com/', getToken: async () => 'tok', fetchImpl: fakeFetch(routes, log) });

test('OData quote escaping', () => assert.strictEqual(Dv.q("o'brien"), "o''brien"));

test('splitName handles formats', () => {
  assert.deepStrictEqual(Dv.splitName('Jane van Doe', 'x@y.z'), { first: 'Jane van', last: 'Doe' });
  assert.deepStrictEqual(Dv.splitName('Doe, Jane', 'x@y.z'), { first: 'Jane', last: 'Doe' });
  assert.deepStrictEqual(Dv.splitName('', 'john.smith@y.z'), { first: 'John', last: 'Smith' });
  assert.deepStrictEqual(Dv.splitName('Cher', 'c@y.z'), { first: '', last: 'Cher' });
});

test('findParticipants: contact beats account, quote-safe, case-insensitive, no lead lookups', async () => {
  const log = [];
  init([
    [/GET .*\/contacts\?/, { json: { value: [{ contactid: '{C1}', fullname: 'Ann', emailaddress1: 'Ann@X.org', jobtitle: 'CEO' }] } }],
    [/GET .*\/accounts\?/, { json: { value: [{ accountid: 'A1', name: 'Ann Co', emailaddress1: 'ann@x.org' }, { accountid: 'A2', name: 'Bob Co', emailaddress1: "bo'b@x.org" }] } }],
    [/GET .*\/systemusers\?/, { json: { value: [] } }]
  ], log);
  const m = await Dv.findParticipants(['ANN@x.org', "bo'b@x.org", 'none@x.org']);
  assert.strictEqual(m['ann@x.org'].type, 'contact');
  assert.strictEqual(m['ann@x.org'].id, 'C1');
  assert.strictEqual(m["bo'b@x.org"].type, 'account');
  assert.ok(!m['none@x.org']);
  assert.ok(log.some((l) => l.url.includes("bo''b@x.org")), 'quote escaped in filter');
  assert.ok(!log.some((l) => /\/leads/.test(l.url)), 'leads must not be queried');
});

test('findParticipants chunks large address lists', async () => {
  const log = [];
  init([[/GET/, { json: { value: [] } }]], log);
  await Dv.findParticipants(Array.from({ length: 45 }, (_, i) => `u${i}@x.org`));
  assert.strictEqual(log.filter((l) => /\/contacts\?/.test(l.url)).length, 3);   // 45 addresses / 20 per request
});

test('trackEmail builds parties, regarding bind and closes the activity', async () => {
  const log = [];
  init([
    [/POST .*\/emails\?/, { json: { activityid: '{E1}' } }],
    [/PATCH .*\/emails\(E1\)/, { status: 204 }]
  ], log);
  const matches = { 'a@x.org': { type: 'contact', id: 'C1' } };
  const id = await Dv.trackEmail({ subject: 'Hi', bodyHtml: '<p>x</p>', isOutgoing: false, messageId: '<m@id>', date: '2026-12-01T10:00:00Z',
    from: { address: 'a@x.org' }, to: [{ address: 'me@o.org' }], cc: [] }, matches, { type: 'opportunity', id: 'O1' });
  assert.strictEqual(id, 'E1');
  const post = log.find((l) => l.method === 'POST').body;
  assert.strictEqual(post.directioncode, false);
  assert.strictEqual(post['regardingobjectid_opportunity_email@odata.bind'], '/opportunities(O1)');
  assert.strictEqual(post.email_activity_parties[0]['partyid_contact@odata.bind'], '/contacts(C1)');
  assert.strictEqual(post.email_activity_parties[0].participationtypemask, 1);
  assert.strictEqual(post.email_activity_parties[1].participationtypemask, 2);
  assert.ok(!('partyid_contact@odata.bind' in post.email_activity_parties[1]));
  const pt = log.find((l) => l.method === 'PATCH');
  assert.deepStrictEqual(pt.body, { statecode: 1, statuscode: 4 });
  assert.ok(pt.headers.Authorization === 'Bearer tok');
});

test('outgoing mail closes as Sent (3)', async () => {
  const log = [];
  init([[/POST .*\/emails\?/, { json: { activityid: 'E2' } }], [/PATCH/, { status: 204 }]], log);
  await Dv.trackEmail({ subject: 's', isOutgoing: true, from: { address: 'me@o.org' }, to: [] }, {}, null);
  assert.deepStrictEqual(log.find((l) => l.method === 'PATCH').body, { statecode: 1, statuscode: 3 });
});

test('401 triggers one token refresh then succeeds', async () => {
  const log = []; let calls = 0; const toks = [];
  Dv.init({ orgUrl: 'https://o', getToken: async (force) => { toks.push(force); return 't'; },
    fetchImpl: async () => (++calls === 1 ? { ok: false, status: 401, headers: { get: () => null }, json: async () => ({}) }
      : { ok: true, status: 200, headers: { get: () => null }, json: async () => ({ UserId: 'U', OrganizationId: 'O' }) }) });
  const w = await Dv.whoAmI();
  assert.strictEqual(w.userId, 'U');
  assert.deepStrictEqual(toks, [false, true]);
});

test('createCase requires contact/account customer', async () => {
  init([], []);
  await assert.rejects(() => Dv.createCase('t', 'd', { type: 'lead', id: '1' }), /Contact or Account/);
});

test('error message surfaced from Dataverse', async () => {
  init([[/POST/, { status: 400, json: { error: { message: 'Bad thing' } } }]], []);
  await assert.rejects(() => Dv.createContact('A B', 'a@b.c'), /Bad thing/);
});

// ---- conversation following ------------------------------------------------------------------
const Thread = require('../src/thread.js');
const Graph = require('../src/graph.js');

test('Thread.info reads root and ancestors from References / In-Reply-To (folded headers)', () => {
  const raw = 'Received: x\r\nMessage-ID: <c@x>\r\nIn-Reply-To: <b@x>\r\nReferences: <a@x>\r\n <b@x>\r\nSubject: Re: hi\r\n';
  const t = Thread.info(raw, '');
  assert.deepStrictEqual(t, { own: '<c@x>', chain: ['<a@x>', '<b@x>'], root: '<a@x>' });
  assert.deepStrictEqual(Thread.info('Message-ID: <solo@x>\r\n', '<solo@x>'), { own: '<solo@x>', chain: [], root: '<solo@x>' });
});

test('Thread.queryIds keeps own + root + latest ancestors under the cap', () => {
  const chain = Array.from({ length: 40 }, (_, i) => `<m${i}@x>`);
  const ids = Thread.queryIds({ own: '<me@x>', chain, root: chain[0] }, 10);
  assert.strictEqual(ids.length, 10);
  assert.ok(ids.includes('<me@x>') && ids.includes('<m0@x>') && ids.includes('<m39@x>'));
});

test('findTrackedByMessageIds maps follow marker and regarding (with annotations)', async () => {
  const log = [];
  init([[/GET .*\/emails\?/, { json: { value: [
    { activityid: '{E1}', messageid: '<a@x>', subject: 's', subcategory: 'Follow conversation', _regardingobjectid_value: '{C1}',
      '_regardingobjectid_value@Microsoft.Dynamics.CRM.lookuplogicalname': 'contact', '_regardingobjectid_value@OData.Community.Display.V1.FormattedValue': 'Kerry Jones' },
    { activityid: 'E2', messageid: '<b@x>', subject: 's', subcategory: null, _regardingobjectid_value: 'X1',
      '_regardingobjectid_value@Microsoft.Dynamics.CRM.lookuplogicalname': 'systemuser' }
  ] } }]], log);
  const rows = await Dv.findTrackedByMessageIds(['<a@x>', '<b@x>', '<a@x>']);
  assert.deepStrictEqual(rows[0], { id: 'E1', messageId: '<a@x>', subject: 's', followed: true, regarding: { type: 'contact', id: 'C1', name: 'Kerry Jones' } });
  assert.strictEqual(rows[1].followed, false);
  assert.strictEqual(rows[1].regarding, null, 'unsupported regarding types are ignored');
  const get = log.find((l) => l.method === 'GET');
  assert.ok(get.headers.Prefer.includes('lookuplogicalname'));
  assert.ok(get.url.includes('subcategory'));
});

test('trackEmail with follow writes the marker; setFollow toggles it', async () => {
  const log = [];
  init([[/POST .*\/emails\?/, { json: { activityid: 'E9' } }], [/PATCH/, { status: 204 }]], log);
  await Dv.trackEmail({ subject: 's', isOutgoing: false, from: { address: 'a@x.org' }, to: [] }, {}, { type: 'account', id: 'A1' }, { follow: true });
  assert.strictEqual(log.find((l) => l.method === 'POST').body.subcategory, 'Follow conversation');
  await Dv.setFollow('E9', false);
  assert.deepStrictEqual(log.filter((l) => l.method === 'PATCH').pop().body, { subcategory: null });
});

test('custom follow column (boolean) is honoured', async () => {
  const log = [];
  Dv.init({ orgUrl: 'https://o', getToken: async () => 't', follow: { field: 'vr_follow', value: true },
    fetchImpl: fakeFetch([[/POST/, { json: { activityid: 'E1' } }], [/PATCH/, { status: 204 }]], log) });
  await Dv.trackEmail({ subject: 's', from: { address: 'a@x.org' }, to: [] }, {}, null, { follow: true });
  assert.strictEqual(log.find((l) => l.method === 'POST').body.vr_follow, true);
  Dv.init({ orgUrl: 'https://o', getToken: async () => 't', follow: { field: 'subcategory', value: 'Follow conversation' }, fetchImpl: fakeFetch([], []) });
});

test('setFollow error explains the closed-email caveat', async () => {
  init([[/PATCH/, { status: 400, json: { error: { message: 'closed' } } }]], []);
  await assert.rejects(() => Dv.setFollow('E1', true), /Two Options/);
});

test('regarding to unsupported type is not bound', async () => {
  const log = [];
  init([[/POST/, { json: { activityid: 'E1' } }], [/PATCH/, { status: 204 }]], log);
  await Dv.trackEmail({ subject: 's', from: { address: 'a@x.org' }, to: [] }, {}, { type: 'systemuser', id: 'U' });
  assert.ok(!Object.keys(log.find((l) => l.method === 'POST').body).some((k) => k.startsWith('regardingobjectid')));
});

test('Graph.conversationMessages: pagination, drafts dropped, mapped and sorted', async () => {
  const calls = [];
  const msg = (id, d, extra) => Object.assign({ id, internetMessageId: `<${id}@x>`, subject: 'S', sentDateTime: d,
    from: { emailAddress: { address: 'ann@x.org', name: 'Ann' } }, toRecipients: [{ emailAddress: { address: 'me@o.org' } }], ccRecipients: [], body: { content: '<p>' + id + '</p>' } }, extra);
  Graph.init({ getToken: async () => 'G', fetchImpl: async (url, o) => {
    calls.push({ url, prefer: o.headers.Prefer });
    const json = /\/me\/messages\/REST1/.test(url) ? { conversationId: "conv'1" }
      : /skip=1/.test(url) ? { value: [msg('m1', '2026-12-01T08:00:00Z')] }
      : { value: [msg('m3', '2026-12-03T08:00:00Z', { from: { emailAddress: { address: 'ME@o.org' } } }), msg('d1', '2026-12-04T08:00:00Z', { isDraft: true })],
          '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/messages?skip=1' };
    return { ok: true, status: 200, json: async () => json };
  } });
  const out = await Graph.conversationMessages('REST1', 'me@o.org');
  assert.deepStrictEqual(out.map((m) => m.messageId), ['<m1@x>', '<m3@x>']);
  assert.strictEqual(out[1].isOutgoing, true);
  assert.strictEqual(out[0].isOutgoing, false);
  assert.ok(calls.some((c) => c.url.includes("conversationId eq 'conv''1'")), 'conversation id escaped');
  assert.ok(calls.some((c) => c.prefer && c.prefer.includes('html')));
});

test('Graph errors are explained', async () => {
  Graph.init({ getToken: async () => 'G', fetchImpl: async () => ({ ok: false, status: 403, json: async () => ({ error: { message: 'Access is denied' } }) }) });
  await assert.rejects(() => Graph.conversationMessages('R', 'me@o.org'), /Microsoft Graph: Access is denied/);
});

// ---- message-id forms, attachments, multi-regarding -------------------------------------------
test('message IDs are stored <bracketed> and looked up in both forms', async () => {
  const log = [];
  init([
    [/POST .*\/emails\?/, { json: { activityid: 'E1' } }], [/PATCH/, { status: 204 }],
    [/GET .*\/emails\?/, { json: { value: [{ activityid: 'E9', messageid: 'bare@x', subject: 's', subcategory: 'Follow conversation' }] } }]
  ], log);
  await Dv.trackEmail({ subject: 's', messageId: 'abc@x', from: { address: 'a@x.org' }, to: [] }, {}, null);
  assert.strictEqual(log.find((l) => l.method === 'POST').body.messageid, '<abc@x>');
  const rows = await Dv.findTrackedByMessageIds(['<bare@x>']);
  const url = decodeURIComponent(log.filter((l) => l.method === 'GET').pop().url);
  assert.ok(url.includes("messageid eq '<bare@x>'") && url.includes("messageid eq 'bare@x'"), 'both forms queried');
  assert.strictEqual(rows[0].messageId, '<bare@x>', 'result normalised to bracket form');
});

test('Thread.info normalises a bare own id', () => {
  assert.strictEqual(Thread.info('References: <a@x>\r\n', 'me@x').own, '<me@x>');
});

test('attachments are uploaded BEFORE the e-mail is closed; a failing file does not abort', async () => {
  const log = [];
  init([
    [/POST .*\/emails\?/, { json: { activityid: 'E1' } }],
    [/POST .*activitymimeattachments/, (u, o) => (JSON.parse(o.body).filename === 'bad.pdf' ? { status: 400, json: { error: { message: 'blocked' } } } : { status: 201, json: {} })],
    [/PATCH/, { status: 204 }]
  ], log);
  const r = await Dv.trackEmailFull({ subject: 's', from: { address: 'a@x.org' }, to: [] }, {}, null,
    { attachments: [{ name: 'ok.pdf', base64: 'QUJD' }, { name: 'bad.pdf', base64: 'QUJD' }] });
  assert.deepStrictEqual(r.attached, ['ok.pdf']);
  assert.deepStrictEqual(r.failed, [{ name: 'bad.pdf', error: 'blocked' }]);
  const order = log.map((l) => l.method + ' ' + (/attachments/.test(l.url) ? 'ATT' : /emails\(/.test(l.url) ? 'CLOSE' : 'EMAIL'));
  assert.deepStrictEqual(order, ['POST EMAIL', 'POST ATT', 'POST ATT', 'PATCH CLOSE']);
  const att = log.find((l) => /attachments/.test(l.url)).body;
  assert.strictEqual(att['objectid_activitypointer@odata.bind'], '/emails(E1)');
  assert.strictEqual(att.objecttypecode, 'email');
});
