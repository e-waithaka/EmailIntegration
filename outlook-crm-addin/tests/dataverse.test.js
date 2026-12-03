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

test('findParticipants: priority contact>lead, quote-safe, case-insensitive', async () => {
  const log = [];
  init([
    [/GET .*\/contacts\?/, { json: { value: [{ contactid: '{C1}', fullname: 'Ann', emailaddress1: 'Ann@X.org', jobtitle: 'CEO' }] } }],
    [/GET .*\/leads\?/, { json: { value: [{ leadid: 'L1', fullname: 'Ann Lead', emailaddress1: 'ann@x.org' }, { leadid: 'L2', fullname: 'Bob', emailaddress1: "bo'b@x.org" }] } }],
    [/GET .*\/accounts\?/, { json: { value: [] } }],
    [/GET .*\/systemusers\?/, { json: { value: [] } }]
  ], log);
  const m = await Dv.findParticipants(['ANN@x.org', "bo'b@x.org", 'none@x.org']);
  assert.strictEqual(m['ann@x.org'].type, 'contact');
  assert.strictEqual(m['ann@x.org'].id, 'C1');
  assert.strictEqual(m["bo'b@x.org"].type, 'lead');
  assert.ok(!m['none@x.org']);
  assert.ok(log.some((l) => l.url.includes("bo''b@x.org")), 'quote escaped in filter');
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
