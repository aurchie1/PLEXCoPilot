// Runs the generated flow definitions against an in-memory SharePoint to check their expressions.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FLOWS } from './build.mjs';
import { TERMS, enrich } from '../engine/engine.mjs';

function evaluate(source, ctx) {
  let i = 0;
  const ws = () => { while (source[i] === ' ') i++; };
  const value = () => {
    ws();
    let v;
    if (source[i] === "'") {
      let s = '';
      for (i++; ; i++) {
        if (i >= source.length) throw new Error(`unterminated string: ${source}`);
        if (source[i] === "'") { if (source[i + 1] !== "'") break; i++; }
        s += source[i];
      }
      i++;
      v = s;
    } else {
      const m = /^(-?\d+|\w+)/.exec(source.slice(i));
      if (!m) throw new Error(`parse error at ${i}: ${source}`);
      i += m[0].length;
      if (/^-?\d+$/.test(m[0])) v = Number(m[0]);
      else if (['null', 'true', 'false'].includes(m[0])) v = JSON.parse(m[0]);
      else {
        assert.equal(source[i++], '(', source);
        const args = [];
        ws();
        while (source[i] !== ')') {
          args.push(value());
          ws();
          if (source[i] === ',') i++;
          else assert.equal(source[i], ')', `missing ) at ${i}: ${source}`);
        }
        i++;
        assert.ok(FN[m[0]] || ctx[m[0]], `unknown function ${m[0]}`);
        v = (FN[m[0]] ?? ctx[m[0]])(...args);
      }
    }
    for (;;) {
      const key = /^\??\['([^']*)'\]/.exec(source.slice(i));
      if (key) { i += key[0].length; v = v?.[key[1]] ?? null; continue; }
      if (source.startsWith('?[', i) || source[i] === '[') {
        i += source[i] === '?' ? 2 : 1;
        const k = value();
        assert.equal(source[i++], ']', source);
        v = v?.[k] ?? null;
        continue;
      }
      return v;
    }
  };
  const result = value();
  ws();
  assert.equal(i, source.length, `trailing text: ${source}`);
  return result;
}

let NOW = '2026-12-28T00:00:00Z';

const FN = {
  concat: (...a) => a.map((x) => x ?? '').join(''),
  if: (c, a, b) => (c ? a : b),
  equals: (a, b) => (a ?? null) === (b ?? null),
  and: (...a) => a.every(Boolean),
  or: (...a) => a.some(Boolean),
  not: (a) => !a,
  coalesce: (...a) => a.find((x) => x != null) ?? null,
  empty: (x) => x == null || x === '' || x.length === 0,
  first: (a) => a?.[0] ?? null,
  toLower: (s) => s.toLowerCase(),
  replace: (s, a, b) => s.replaceAll(a, b),
  contains: (s, a) => s.includes(a),
  int: (x) => { assert.match(String(x), /^-?\d+(\.0+)?$/, `int(${x})`); return Math.trunc(Number(x)); },
  formatNumber: (x) => String(Math.round(x)),
  greater: (a, b) => a > b,
  greaterOrEquals: (a, b) => a >= b,
  length: (a) => a.length,
  add: (a, b) => a + b,
  string: (x) => (typeof x === 'object' ? JSON.stringify(x) : String(x)),
  union: (...a) => (Array.isArray(a[0]) ? [...new Set(a.flat())] : Object.assign({}, ...a)),
  convertToUtc: (s) => new Date(Date.parse(`${s}Z`) + 5 * 3600000).toISOString(),
  json: JSON.parse,
  split: (s, a) => s.split(a),
  join: (a, s) => a.join(s),
  skip: (a, n) => a.slice(n),
  range: (from, n) => Array.from({ length: n }, (_, i) => from + i),
  mod: (a, b) => a % b,
  sub: (a, b) => a - b,
  trim: (s) => (s ?? '').trim(),
  endsWith: (s, a) => s.endsWith(a),
  utcNow: () => NOW,
  ticks: (s) => { assert.ok(s, 'ticks(null)'); return Date.parse(s) * 10000; },
  mul: (a, b) => a * b,
  less: (a, b) => a < b,
  last: (a) => a?.at(-1) ?? null,
  startsWith: (s, a) => s.startsWith(a),
  convertFromUtc: (s, zone, format) => {
    assert.equal(zone, 'Eastern Standard Time');
    if (format?.startsWith('yyyy')) return new Date(Date.parse(s) - 5 * 3600000).toISOString().slice(0, 19);
    return new Intl.DateTimeFormat('en-GB', { timeZone: 'America/New_York', hour: '2-digit', minute: '2-digit' }).format(new Date(s));
  },
  take: (a, n) => { assert.ok(n >= 0, `take(${n})`); return a.slice(0, n); },
  min: Math.min,
  div: (a, b) => Math.trunc(a / b),
  formatDateTime: (s, format) => ({
    'yyyy-MM-ddT00:00:00': `${s.slice(0, 10)}T00:00:00`,
    'yyyy-MM-ddTHH:mm:ssZ': `${s.slice(0, 19)}Z`,
    'yyyy-MM-dd': s.slice(0, 10),
    'yyyyMMdd': s.slice(0, 10).replaceAll('-', ''),
  })[format] ?? s.replace(/[-:]/g, '').replace('T', '_').slice(0, 15),
  encodeUriComponent: encodeURIComponent,
  decodeUriComponent: decodeURIComponent,
};

// Just enough OData for the filters the flows build.
function odata(filter, row) {
  const js = filter
    .replace(/(\w+) ge datetime'([^']+)'/g, (_, f, v) => `(Date.parse(r.${f}) >= ${Date.parse(v)})`)
    .replace(/(\w+) (eq|ne) ('(?:[^']|'')*'|null|\d+)/g, (_, f, op, v) => {
      const literal = v.startsWith("'") ? JSON.stringify(v.slice(1, -1).replaceAll("''", "'")) : v;
      const field = v === '1' || v === '0' ? `Number(r.${f} ?? NaN)` : `(r.${f} ?? null)`;
      return `${field} ${op === 'eq' ? '===' : '!=='} ${literal}`;
    })
    .replace(/ and /g, ' && ')
    .replace(/ or /g, ' || ');
  return new Function('r', `return ${js}`)(row);
}

function run(name, db, trigger, files = {}) {
  const { body } = FLOWS.find((f) => f.name === name);
  const results = {};
  let item;
  const loop = {};
  const ctx = {
    items: (n) => loop[n],
    triggerBody: () => trigger,
    triggerOutputs: () => ({ 'body/ID': trigger.ID, 'body/Author/Email': trigger.email }),
    outputs: (n) => { assert.ok(n in results, `no output ${n}`); return results[n]; },
    body: (n) => { assert.ok(n in results, `no body ${n}`); return results[n]; },
    item: () => item,
  };
  const resolve = (v) => {
    if (typeof v === 'string') return v.startsWith('@') ? evaluate(v.slice(1), ctx) : v;
    if (v && typeof v === 'object') return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, resolve(x)]));
    return v;
  };
  const request = (p) => {
    const uri = resolve(p['parameters/uri']);
    if (uri.endsWith('/AttachmentFiles')) {
      return { value: Object.keys(files).map((n) => ({ FileName: n, ServerRelativeUrl: `/sites/PLEX/${n}` })) };
    }
    if (uri.includes('GetFileByServerRelativePath')) {
      const path = decodeURIComponent(/@p='(.*)'$/.exec(uri)[1]).replaceAll("''", "'");
      return String(files[path.replace('/sites/PLEX/', '')]);
    }
    const file = /Files\/add\(url='([^']+)'/.exec(uri);
    if (file) {
      files[file[1]] = resolve(p['parameters/body']);
      return {};
    }
    const [, list, id, query] = /getbytitle\('(\w+)'\)\/items(?:\((\d+)\))?(?:\?(.*))?/.exec(uri);
    const rows = (db[list] ??= []);
    if (p['parameters/method'] === 'DELETE') {
      rows.splice(rows.findIndex((r) => r.Id === Number(id)), 1);
      return {};
    }
    if (p['parameters/method'] === 'GET') {
      if (id) return { ...rows.find((r) => r.Id === Number(id)) };
      const q = new URLSearchParams(query);
      let found = q.get('$filter') ? rows.filter((r) => odata(q.get('$filter'), r)) : rows;
      const order = q.get('$orderby')?.split(',').map((s) => s.split(' '));
      if (order) {
        found = [...found].sort((a, b) => {
          for (const [f, dir] of order) {
            if (a[f] !== b[f]) return (a[f] < b[f] ? -1 : 1) * (dir === 'desc' ? -1 : 1);
          }
          return 0;
        });
      }
      return { value: found.slice(0, Number(q.get('$top'))).map((r) => ({ ...r })) };
    }
    const data = JSON.parse(resolve(p['parameters/body']));
    if (id) Object.assign(rows.find((r) => r.Id === Number(id)), data);
    else rows.push({ Id: rows.length + 1, ...data });
    return {};
  };
  // SharePoint connector reads return ID and wrap choice values.
  const connector = ({ host: { operationId }, parameters: p }) => {
    if (operationId === 'HttpRequest') return request(p);
    return { value: (db[p.table] ??= []).map((r) => ({ ...r, ID: r.Id, ...(r.PL_assignmentStatus && { PL_assignmentStatus: { Value: r.PL_assignmentStatus } }) })) };
  };
  let response;
  let stopped = false;
  const execute = (actions) => {
    for (const [n, a] of Object.entries(actions)) {
      if (stopped || Object.values(a.runAfter ?? {}).some((s) => !s.includes('Succeeded'))) continue;
      if (a.type === 'Compose') results[n] = resolve(a.inputs);
      else if (a.type === 'OpenApiConnection') results[n] = connector(a.inputs);
      else if (a.type === 'Query') {
        results[n] = resolve(a.inputs.from).filter((x) => { item = x; return resolve(a.inputs.where); });
      } else if (a.type === 'Select') {
        results[n] = resolve(a.inputs.from).map((x) => { item = x; return resolve(a.inputs.select); });
      } else if (a.type === 'Scope') execute(a.actions);
      else if (a.type === 'Terminate') stopped = true;
      else if (a.type === 'Foreach') {
        for (const x of resolve(a.foreach)) { loop[n] = x; execute(a.actions); }
      } else if (a.type === 'If') {
        if (resolve(a.expression.equals[0])) execute(a.actions);
      } else if (a.type === 'Switch') {
        const value = resolve(a.expression);
        execute((Object.values(a.cases).find((c) => c.case === value) ?? a.default).actions);
      } else if (a.type === 'Response') response = resolve(a.inputs.body);
    }
  };
  execute(body.actions);
  return response;
}

const assignment = (Id, extra) => ({
  Id, Title: `A${Id}`, ClaimId: `C${Id}`, UserId: null, PL_assignmentStatus: 'PendingAward', PL_Bucket: 6,
  PL_Sensitive: '0', PL_Excluded: false, PL_ALS: false, PL_BWN: false, PL_Accrued: false, DaysAssignedToRO: 1, ...extra,
});
let userId = 0;
const user = (email, extra) => ({ Id: ++userId, Title: email, UserEmail: email, Team: 'T1', ...extra });

test('PickNextClaim applies bucket order and qualifications', () => {
  const db = {
    PLEX_Users: [user('a@x.gov'), user('s@x.gov', { IsALS: true, IsAccrued: true, SensitiveLevel: '7' })],
    PLEX_ClaimAssignments: [
      assignment(1, { PL_Bucket: 1, PL_ALS: true }),
      assignment(2, { PL_Bucket: 2, PL_Sensitive: '6' }),
      assignment(3, { PL_Bucket: 2, PL_Accrued: true }),
      assignment(4, { DaysAssignedToRO: 5 }),
      assignment(5, { DaysAssignedToRO: 9 }),
    ],
  };
  const pick = (email, phase) => run('PLEX - Pick Next Claim', db, { text: email, text_1: 'N', text_2: phase });
  assert.equal(pick('a@x.gov', 'gap').assignmentId, 'A5');
  assert.equal(pick('s@x.gov', 'gap').assignmentId, 'A1');
  assert.equal(db.PLEX_ClaimAssignments[0].PL_GAPerOfRecord, 's@x.gov');
  assert.equal(db.PLEX_ClaimAssignments[0].PL_GappedByTeam, undefined);
  assert.equal(pick('a@x.gov', 'auth').found, false);
});

test('PickNextClaim never gives a GAPer their own claim unless self-auth', () => {
  const own = { PL_assignmentStatus: 'PendingAuth', PL_GAPerOfRecord: "o'b@x.gov" };
  const db = { PLEX_Users: [user("o'b@x.gov", { IsSelfAuthorizer: true })], PLEX_ClaimAssignments: [assignment(1, own)] };
  const pick = () => run('PLEX - Pick Next Claim', db, { text: "o'b@x.gov", text_1: 'N', text_2: 'auth' });
  assert.equal(pick().found, false);
  db.PLEX_ClaimAssignments[0].PL_SelfAuth = true;
  assert.equal(pick().found, true);
});

test('PickNextClaim steers self-auth GAP claims to non-authorizer self-authorizers within a bucket', () => {
  const pick = (who, claims) => run('PLEX - Pick Next Claim',
    { PLEX_Users: [user('u@x.gov', who)], PLEX_ClaimAssignments: claims.map((c) => ({ ...c })) },
    { text: 'u@x.gov', text_1: 'N', text_2: 'gap' }).assignmentId;
  const selfAuth = assignment(1, { PL_SelfAuth: true, DaysAssignedToRO: 5 });
  const older = assignment(2, { DaysAssignedToRO: 9 });
  const nonAuth = { IsSelfAuthorizer: true, CanAuth: false };
  assert.equal(pick(nonAuth, [selfAuth, older]), 'A1');
  assert.equal(pick(nonAuth, [selfAuth, assignment(2, { PL_Bucket: 2 })]), 'A2');
  assert.equal(pick({ IsSelfAuthorizer: true, CanAuth: true }, [selfAuth, older]), 'A2');
  const oldest = { ...selfAuth, DaysAssignedToRO: 20 };
  assert.equal(pick({ IsSelfAuthorizer: true, CanAuth: true }, [oldest, older]), 'A1');
  assert.equal(pick({}, [oldest, older]), 'A2');
  assert.equal(pick({}, [oldest, assignment(2, { PL_Bucket: 7 })]), 'A1');
  // A self-authorizer who could not keep an atty fee claim is treated like everyone else.
  assert.equal(pick(nonAuth, [{ ...oldest, PL_Bucket: 5 }, { ...older, PL_Bucket: 5 }]), 'A2');
});

test('A veteran\'s claims are picked and reassigned as a group', () => {
  const vet = (Id, extra) => assignment(Id, { VeteranKey: 'V1', ...extra });
  const db = {
    PLEX_Users: [user('a@x.gov'), user('b@x.gov'), user('als@x.gov', { IsALS: true })],
    PLEX_ClaimAssignments: [
      vet(1, { DaysAssignedToRO: 9 }),
      vet(2),
      vet(3, { PL_ALS: true, PL_Bucket: 1, UserId: 'other@x.gov' }),
      vet(4, { PL_assignmentStatus: 'Closed' }),
      assignment(5, { VeteranKey: 'V2' }),
    ],
  };
  const rows = db.PLEX_ClaimAssignments;
  const pick = (email) => run('PLEX - Pick Next Claim', db, { text: email, text_1: 'N', text_2: 'gap' });
  const move = (toEmail) => run('PLEX - Reassign Claim', db, { text: 'A1', text_1: toEmail, text_2: 'coach@x.gov' });
  assert.equal(pick('a@x.gov').assignmentId, 'A1');
  assert.deepEqual(rows.map((r) => r.UserId), ['a@x.gov', 'a@x.gov', 'other@x.gov', null, null]);

  assert.equal(move('a@x.gov').message, 'choose a different person');
  assert.equal(move('b@x.gov').message, 'not qualified for claim C3');
  assert.equal(move('als@x.gov').message, '3 claim(s) reassigned');
  assert.deepEqual(rows.map((r) => r.UserId), ['als@x.gov', 'als@x.gov', 'als@x.gov', null, null]);
  assert.equal(rows[0].PL_GAPerOfRecord, 'als@x.gov');
  assert.equal(rows[0].PL_ReassignedFrom, 'a@x.gov');

  Object.assign(rows[0], { UserId: null, PL_GAPerOfRecord: null });
  assert.equal(pick('a@x.gov').assignmentId, 'A5');
});

test('A self-auth request also takes the veteran\'s other GAP claims', () => {
  const vet = (Id, extra) => assignment(Id, { VeteranKey: 'V1', ...extra });
  const db = {
    PLEX_Users: [user('s@x.gov', { IsSelfAuthorizer: true })],
    PLEX_ClaimAssignments: [
      vet(1, { PL_SelfAuth: true }),
      vet(2),
      vet(3, { PL_Bucket: 5 }),
      vet(4, { PL_assignmentStatus: 'PendingAuth' }),
      assignment(5, { DaysAssignedToRO: 9 }),
    ],
  };
  const picked = run('PLEX - Pick Next Claim', db, { text: 's@x.gov', text_1: 'N', text_2: 'selfauth' });
  assert.equal(picked.assignmentId, 'A1');
  assert.deepEqual(db.PLEX_ClaimAssignments.map((r) => r.UserId), ['s@x.gov', 's@x.gov', 's@x.gov', null, null]);
});

test('TransitionStatus routes, self-auth keeps, and MarkSensitive clears unqualified people', () => {
  const db = {
    PLEX_Users: [user('g@x.gov', { IsSelfAuthorizer: true })],
    PLEX_ClaimAssignments: [
      assignment(1, { UserId: 'g@x.gov', PL_GAPerOfRecord: 'g@x.gov', PL_SelfAuth: true }),
      assignment(2, { UserId: 'g@x.gov', PL_GAPerOfRecord: 'g@x.gov' }),
    ],
  };
  const [kept, released] = db.PLEX_ClaimAssignments;
  const go = (id, card, extra) => run('PLEX - Transition Status', db, { text: id, text_1: card, text_2: 'g@x.gov', ...extra });
  assert.equal(go('A1', 'GapComplete').newStatus, 'PendingAuth');
  assert.equal(kept.UserId, 'g@x.gov');
  assert.equal(go('A2', 'GapComplete').success, true);
  assert.equal(released.PL_GappedByTeam, 'T1');
  assert.equal(released.UserId, null);
  assert.equal(go('A2', 'Authorize').message, 'requiresConcurrence is required');
  assert.equal(go('A2', 'ConcurDenied').success, false);
  assert.equal(go('A2', 'ReturnForAwardCorrection').bucket, 4);
  assert.equal(released.UserId, 'g@x.gov');
  assert.equal(released.PL_reworkCount, 1);
  assert.equal(released.PL_AuthByTeam ?? null, null);
  go('A2', 'CorrectionComplete');
  released.PL_AuthOfRecord = 'g@x.gov';
  assert.equal(go('A2', 'Authorize', { boolean: true }).newStatus, 'PendingConcur');
  assert.equal(released.PL_AuthByTeam, 'T1');
  assert.equal(go('A1', 'MarkSensitive').success, true);
  assert.equal(kept.PL_Sensitive, '6');
  assert.equal(kept.UserId, null);
  assert.equal(kept.PL_AuthOfRecord, null);
  assert.equal(go('A1', 'ExcludeClaim', { text_3: 'dup' }).success, true);
  assert.equal(kept.PL_Excluded, true);
  assert.equal(db.PLEX_StatusHistory.length, 7);
});

test('History records who acted and the time and lease measures', () => {
  NOW = '2026-12-28T12:00:00Z';
  const db = {
    PLEX_Users: [user('a@x.gov')],
    PLEX_ClaimAssignments: [assignment(1, { PL_currentStatusTime: '2026-12-28T10:00:00Z' })],
  };
  run('PLEX - Pick Next Claim', db, { text: 'a@x.gov', text_1: 'N', text_2: 'gap' });
  NOW = '2026-12-28T12:25:00Z';
  run('PLEX - Transition Status', db, { text: 'A1', text_1: 'GapComplete', text_2: 'a@x.gov' });
  const [picked, done] = db.PLEX_StatusHistory;
  assert.deepEqual([picked.Card, picked.ChangedBy, picked.MinutesInStatus, picked.MinutesHeld, picked.LeaseMinutesLeft],
    ['picked gap', 'a@x.gov', 120, null, null]);
  assert.deepEqual([done.ActorTeam, done.Holder, done.ActionTime, done.MinutesInStatus, done.MinutesHeld, done.LeaseMinutesLeft],
    ['T1', 'a@x.gov', NOW, 145, 25, 35]);
  NOW = '2026-12-28T00:00:00Z';
});

test('PickNextClaim handles self-auth and concurrence requests', () => {
  const db = {
    PLEX_Users: [user('a@x.gov', { IsSelfAuthorizer: true }), user('c@x.gov', { IsAssistantCoach: true, Team: 'T2' })],
    PLEX_ClaimAssignments: [
      assignment(1, { DaysAssignedToRO: 9 }),
      assignment(2, { PL_SelfAuth: true }),
      assignment(3, { PL_assignmentStatus: 'PendingAuth' }),
    ],
  };
  const pick = (who, phase) => run('PLEX - Pick Next Claim', db, { text: who, text_1: 'N', text_2: phase });
  const go = (who, id, card, extra) => run('PLEX - Transition Status', db, { text: id, text_1: card, text_2: who, ...extra });
  assert.equal(pick('c@x.gov', 'selfauth').found, false);
  assert.equal(pick('a@x.gov', 'selfauth').assignmentId, 'A2');
  assert.equal(pick('a@x.gov', 'auth').assignmentId, 'A3');
  const claim = db.PLEX_ClaimAssignments[2];
  go('a@x.gov', 'A3', 'Authorize', { boolean: true });
  assert.deepEqual([claim.PL_assignmentStatus, claim.UserId, claim.PL_AuthOfRecord], ['PendingConcur', null, 'a@x.gov']);
  assert.equal(pick('a@x.gov', 'concur').found, false);
  assert.equal(pick('c@x.gov', 'concur').assignmentId, 'A3');

  NOW = '2026-12-28T02:00:00Z';
  run('PLEX - Release Stale Claims', db, {});
  assert.deepEqual([claim.UserId, claim.PL_AuthOfRecord], [null, 'a@x.gov']);
  pick('c@x.gov', 'concur');
  go('c@x.gov', 'A3', 'ConcurApproved');
  const closed = db.PLEX_StatusHistory.at(-1);
  assert.deepEqual([closed.ToStatus, closed.CreditTo, closed.CreditTeam], ['Closed', 'a@x.gov', 'T1']);

  Object.assign(claim, { PL_assignmentStatus: 'PendingAuth', UserId: 'a@x.gov' });
  assert.equal(go('a@x.gov', 'A3', 'ContinueAtAuth').success, false);
  go('a@x.gov', 'A3', 'ContinueAtAuth', { boolean: true });
  assert.equal(claim.PL_assignmentStatus, 'PendingConcur');
  pick('c@x.gov', 'concur');
  go('c@x.gov', 'A3', 'ConcurApproved');
  const continued = db.PLEX_StatusHistory.at(-1);
  assert.deepEqual([continued.ToStatus, continued.CreditTo], ['ContinuedAtAuth', 'a@x.gov']);
  NOW = '2026-12-28T00:00:00Z';
});

test('DashboardStats counts today by team and person', () => {
  NOW = '2026-12-28T18:00:00Z';
  const row = (Card, ToStatus, extra) => ({ Card, ToStatus, ActionTime: '2026-12-28T15:00:00Z', ChangedBy: 'a@x.gov', ActorTeam: 'T1', ...extra });
  const db = {
    PLEX_Users: [user('a@x.gov'), user('b@x.gov'), user('c@x.gov', { Team: 'T2' })],
    PLEX_StatusHistory: [
      row('GapComplete', 'PendingAuth'),
      row('Authorize', 'Closed'),
      row('ConcurApproved', 'Closed', { ChangedBy: 'c@x.gov', ActorTeam: 'T2', CreditTo: 'b@x.gov', CreditTeam: 'T1' }),
      row('Authorize', 'PendingConcur'),
      row('ContinueAtAuth', 'ContinuedAtAuth'),
      // Claims already past award when first imported were not GAPped today.
      row('ingestion', 'PendingAuth'),
      row('ingestion', 'PendingAuth', { FromStatus: 'PendingAward', ActorTeam: '' }),
      // 04:00 UTC is still yesterday at the station.
      row('GapComplete', 'PendingAuth', { ActionTime: '2026-12-28T04:00:00Z' }),
    ],
    PLEX_ClaimAssignments: [assignment(1, { PL_SelfAuth: true }), assignment(2, { PL_assignmentStatus: 'PendingConcur' })],
  };
  run('PLEX - Dashboard Stats', db, {});
  run('PLEX - Dashboard Stats', db, {});
  assert.equal(db.PLEX_Stats.length, 2);
  const stats = JSON.parse(db.PLEX_Stats.find((r) => r.Title === 'today').StatsJson);
  assert.deepEqual(stats.totals, { g: 1, c: 2, n: 1 });
  assert.deepEqual(stats.available, { award: 1, selfauth: 1, auth: 0, concur: 1 });
  assert.deepEqual(stats.teams, [{ t: 'T1', g: 1, c: 2, n: 1 }, { t: 'T2', g: 0, c: 0, n: 0 }]);
  assert.deepEqual(stats.users.map((u) => [u.g, u.c]), [[1, 1], [0, 1], [0, 0]]);
  NOW = '2026-12-28T00:00:00Z';
});

test('DashboardStats keeps one report row per day with all actions and open inventory', () => {
  NOW = '2026-12-28T18:00:00Z';
  const row = (Card, extra) => ({ Card, ToStatus: 'PendingAward', ActionTime: '2026-12-28T15:00:00Z', ChangedBy: 'A@x.gov', ActorTeam: 'T1', ...extra });
  const db = {
    PLEX_Users: [user('a@x.gov')],
    PLEX_StatusHistory: [
      row('GapComplete', { ToStatus: 'PendingAuth', MinutesHeld: 12, DaysPending: 130 }),
      row('released', { ChangedBy: 'PLEX - Release Stale Claims', Holder: 'b@x.gov', ActorTeam: 'T2', MinutesHeld: 61 }),
      row('ReturnToRVSR'),
      row('reentry'),
    ],
    PLEX_ClaimAssignments: [
      assignment(1, { PL_Bucket: 2, DaysPending: 140, PL_Backlog: true }),
      assignment(2, { PL_assignmentStatus: 'Closed' }),
      assignment(3, { PL_Excluded: true }),
    ],
  };
  run('PLEX - Dashboard Stats', db, {});
  run('PLEX - Dashboard Stats', db, {});
  const days = db.PLEX_Stats.filter((r) => r.DayKey);
  assert.equal(days.length, 1);
  assert.deepEqual([days[0].Title, days[0].DayKey], ['d-20261228', 20261228]);
  assert.deepEqual(days[0].StatsJson.split('~'), ['G|a@x.gov|T1|12|130', 'L|b@x.gov|T2|61|', 'R|a@x.gov|T1||']);
  assert.equal(days[0].Inventory, '2|140|1|0');
  NOW = '2026-12-28T00:00:00Z';
});

test('EnrichClaim stamps the GAP team when ingestion advances the claim', () => {
  const db = {
    PLEX_Users: [user('g@x.gov')],
    PLEX_ClaimAssignments: [assignment(1, { PL_GAPerOfRecord: 'g@x.gov', UserId: 'g@x.gov' })],
    PLEX_Claims: [{ Title: 'C1', LifecyclePhase: 'Awaiting Authorization' }],
  };
  run('PLEX - Enrich Claim', db, { ID: 1 });
  assert.equal(db.PLEX_ClaimAssignments[0].PL_assignmentStatus, 'PendingAuth');
  assert.equal(db.PLEX_ClaimAssignments[0].PL_GappedByTeam, 'T1');
});

test('ImportWorkQueue adds, updates, reopens, and never closes missing claims', () => {
  const header = 'Claim ID,Date of Claim,Days Pending,Lifecycle Phase,Days Assigned to RO,Veteran Flash,Team,Veteran Name,Assigned To';
  const line = (id, days, phase, flash = '') => `="${id}",="01/02/2026",="${days}",="${phase}",="7",${flash},="T1","DOE, ""JD"" JOHN",`;
  const csv = (...lines) => ({ 'export.csv': '\uFEFF' + [header, ...lines].join('\r\n') + '\r\n' });
  const db = { PLEX_Users: [user('i@x.gov', { CanImport: true }), user('n@x.gov')], PLEX_Imports: [{ Id: 1 }] };
  const load = (files, email = 'i@x.gov') => {
    run('PLEX - Import Work Queue', db, { ID: 1, email }, files);
    return db.PLEX_Imports[0];
  };
  const first = csv(line('1', 10, 'Awaiting Award', '"Homeless, ALS"'), line('2', -63, 'Active Development'), line('3', 30, 'Awaiting Authorization'));

  assert.equal(load(first, 'n@x.gov').ImportStatus, 'Rejected');
  assert.equal(db.PLEX_Claims, undefined);

  assert.equal(load(first).Result, '3 claims in file. New: 3. Added to queue: 2.');
  assert.equal(db.PLEX_Claims[0].VeteranFlash, 'Homeless, ALS');
  assert.equal(db.PLEX_Claims[0].DateOfClaim, '2026-01-02T12:00:00Z');
  assert.equal(db.PLEX_Claims[1].DaysPending, -63);
  assert.deepEqual(db.PLEX_ClaimAssignments.map((a) => a.Title), ['A-1', 'A-3']);

  const [one, three] = db.PLEX_ClaimAssignments;
  Object.assign(one, { PL_assignmentStatus: 'Closed', PL_GAPerOfRecord: 'g@x.gov', UserId: 'g@x.gov' });
  Object.assign(three, { PL_Excluded: true });
  load(csv(line('1', 11, 'Active Development'), line('3', 31, 'Awaiting Authorization')));
  assert.equal(one.PL_assignmentStatus, null);
  assert.equal(one.UserId, null);
  assert.equal(one.DaysPending, 11);
  assert.equal(three.DaysPending, 30);
  assert.equal(db.PLEX_Claims.length, 3);
  assert.equal(db.PLEX_ClaimAssignments.length, 2);
  assert.equal(db.PLEX_StatusHistory.length, 1);

  // An RVSR correction stays put until the export brings it back to Awaiting Award.
  Object.assign(one, { PL_assignmentStatus: 'RVSRCorrection', PL_GAPerOfRecord: 'g@x.gov', UserId: 'g@x.gov', PL_reworkCount: 1 });
  load(csv(line('1', 12, 'Active Development')));
  load(csv(line('1', 13, 'Awaiting Authorization')));
  assert.equal(one.PL_assignmentStatus, 'RVSRCorrection');
  load(csv(line('1', 14, 'Awaiting Award')));
  assert.deepEqual([one.PL_assignmentStatus, one.UserId, one.PL_GAPerOfRecord, one.PL_reworkCount], [null, null, null, null]);
  assert.equal(db.PLEX_StatusHistory.length, 2);

  assert.equal(load({ 'bad.csv': 'Claim ID,Team\n1,T' }).ImportStatus, 'Failed');
  assert.match(load({}).Result, /No \.csv file was found on import item 1/);
});

test('ImportWorkQueue honors Assigned To and keeps leases on repeat imports', () => {
  const header = 'Claim ID,Date of Claim,Days Pending,Lifecycle Phase,Days Assigned to RO,Team,Assigned To';
  const line = (id, team, who) => `${id},01/02/2026,1,Awaiting Award,7,${team},${who}`;
  const rows = [
    line(1, 'A&A Distribution', 'jeffery *herring'), line(2, 'RVSR 4', ''), line(3, 'VSR 4', 'bryan *holtz'),
    line(4, 'VSR 4', 'some *outsider'), line(5, 'VSR 4', ''), line(6, 'A&A Distribution', ''), line(7, 'VSR 4', 'jeffery *herring'),
  ];
  const files = () => ({ 'e.csv': [header, ...rows].join('\n') });
  const db = { PLEX_Users: [user('i@x.gov', { CanImport: true }), user('bryan.holtz@x.gov', { Title: 'Holtz' })], PLEX_Imports: [{ Id: 1 }] };
  const load = () => run('PLEX - Import Work Queue', db, { ID: 1, email: 'i@x.gov' }, files());
  NOW = '2026-12-28T12:00:00Z';
  load();
  const held = () => db.PLEX_ClaimAssignments.map((a) => a.UserId ?? null);
  assert.deepEqual(held(), [null, null, 'bryan.holtz@x.gov', 'export:some outsider', null, null, 'export:jeffery herring']);
  const [, , holtz, , returned] = db.PLEX_ClaimAssignments;
  assert.equal(holtz.PL_GAPerOfRecord, 'bryan.holtz@x.gov');
  assert.equal(returned.PL_Returned, true);

  Object.assign(holtz, { UserId: null, AssignedTo: null, PL_LeaseStart: null });
  NOW = '2026-12-28T15:00:00Z';
  load();
  assert.equal(holtz.UserId, null);
  rows[3] = line(4, 'A&A Distribution', '');
  load();
  assert.equal(db.PLEX_ClaimAssignments[3].UserId, null);
  NOW = '2026-12-28T00:00:00Z';
});

test('ReleaseStaleClaims applies the lease and the afternoon heartbeat', () => {
  const held = (Id, start, extra) => assignment(Id, { UserId: 'a@x.gov', PL_GAPerOfRecord: 'a@x.gov', PL_LeaseStart: start, ...extra });
  const released = (now, lastAction, ...claims) => {
    NOW = now;
    const db = { PLEX_Users: [user('a@x.gov', { LastAction: lastAction })], PLEX_ClaimAssignments: claims };
    run('PLEX - Release Stale Claims', db, {});
    return claims.filter((c) => c.UserId === null).map((c) => c.Id);
  };
  // 17:00Z is noon Eastern: only the 60 minute lease applies.
  assert.deepEqual(released('2026-12-28T17:00:00Z', null,
    held(1, '2026-12-28T16:00:00Z'), held(2, '2026-12-28T16:10:00Z'),
    held(3, '2026-12-28T10:00:00Z', { PL_assignmentStatus: 'AwardCorrection' }),
    held(4, '2026-12-28T10:00:00Z', { PL_Returned: true }),
    held(5, '2026-12-28T10:00:00Z', { UserId: 'export:x y' })), [1]);
  // 20:00Z is 3 PM Eastern.
  assert.deepEqual(released('2026-12-28T20:00:00Z', null, held(1, '2026-12-28T19:20:00Z')), [1]);
  assert.deepEqual(released('2026-12-28T20:00:00Z', '2026-12-28T19:45:00Z', held(1, '2026-12-28T19:20:00Z')), []);
  assert.deepEqual(released('2026-12-28T19:45:00Z', null, held(1, '2026-12-28T19:05:00Z')), []);
  NOW = '2026-12-28T00:00:00Z';
});

test('PickNextClaim enforces configured limits and work modes', () => {
  const db = {
    PLEX_Users: [user('a@x.gov')],
    PLEX_Config: [{ Title: 'GapCap', Value: '1' }],
    PLEX_ClaimAssignments: [assignment(1), assignment(2)],
  };
  const pick = (phase) => run('PLEX - Pick Next Claim', db, { text: 'a@x.gov', text_1: 'N', text_2: phase });
  assert.equal(pick('gap').found, true);
  assert.ok(db.PLEX_Users[0].LastAction);
  assert.equal(pick('gap').bucketLabel, 'You are at your GAP claim limit');
  db.PLEX_Config = [{ Title: 'GapWorkOnly', Value: 'yes' }];
  assert.equal(pick('auth').bucketLabel, 'The station is on GAP work only');
});

test('RVSR corrections, closed and continued claims do not count against caps', () => {
  const done = ['RVSRCorrection', 'Closed', 'ContinuedAtAuth'].map((status, i) =>
    assignment(i + 1, { UserId: 'a@x.gov', PL_assignmentStatus: status }));
  const db = {
    PLEX_Users: [user('a@x.gov', { CanAuth: true })],
    PLEX_Config: [{ Title: 'GapCap', Value: '1' }, { Title: 'TotalCap', Value: '1' }],
    PLEX_ClaimAssignments: [...done, assignment(4)],
  };
  assert.equal(run('PLEX - Pick Next Claim', db, { text: 'a@x.gov', text_1: 'N', text_2: 'gap' }).assignmentId, 'A4');
});

test('ArchiveHistory moves the oldest rows to CSV only past the limit', () => {
  const rows = (n) => Array.from({ length: n }, (_, i) => ({ Id: i + 1, ClaimId: `C${i + 1}`, Card: 'a "b"', ActionTime: NOW }));
  const db = { PLEX_Config: [{ Title: 'HistoryMaxRows', Value: '4' }], PLEX_StatusHistory: rows(4) };
  const files = {};
  run('PLEX - Archive History', db, {}, files);
  assert.equal(db.PLEX_StatusHistory.length, 4);
  assert.deepEqual(files, {});
  db.PLEX_StatusHistory = rows(5);
  run('PLEX - Archive History', db, {}, files);
  assert.deepEqual(db.PLEX_StatusHistory.map((r) => r.Id), [4, 5]);
  const csv = Object.values(files)[0].split('\r\n');
  assert.equal(csv.length, 4);
  assert.equal(csv[1], `"1","C1","","","","a ""b""","","${NOW}"${',""'.repeat(12)}`);
});

test('EnrichClaim flags match the engine and settle without looping', () => {
  const claims = [
    { veteranFlash: 'ALS; Homeless', daysPending: 10, epCode: '400' },
    { veteranFlash: 'Also Blue Water Navy', daysPending: 200, epCode: '165' },
    { veteranFlash: 'Purple Heart, Potential Attorney Fee', daysPending: 1, epCode: '010' },
    { veteranFlash: 'Signals', specialIssues: 'Terminally Ill', daysPending: 126, epCode: '110' },
  ];
  for (const claim of claims) {
    const db = {
      PLEX_TermLists: Object.entries(TERMS).flatMap(([ListName, t]) => t.map((Title) => ({ ListName, Title }))),
      PLEX_ClaimAssignments: [{ Id: 1, Title: 'A1', ClaimId: 'C1' }],
      PLEX_Claims: [{
        Title: 'C1', VeteranFlash: claim.veteranFlash, SpecialIssues: claim.specialIssues, EPCode: claim.epCode,
        DaysPending: claim.daysPending, LifecyclePhase: 'Awaiting Award',
      }],
    };
    run('PLEX - Enrich Claim', db, { ID: 1 });
    const row = db.PLEX_ClaimAssignments[0];
    for (const [k, v] of Object.entries(enrich({ ...claim, status: 'PendingAward' }))) assert.equal(row[k], v, `${claim.veteranFlash} ${k}`);
    assert.equal(row.PL_Accrued, claim.epCode === '165');
    assert.equal(row.PL_assignmentStatus, 'PendingAward');
    const settled = JSON.stringify(db);
    run('PLEX - Enrich Claim', db, { ID: 1 });
    assert.equal(JSON.stringify(db), settled);
  }
});
