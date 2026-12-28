import { test } from 'node:test';
import assert from 'node:assert/strict';
import { enrich, pickNext, transition, compareClaims, assign, advanceToAuth } from './engine.mjs';

const mk = (o) => {
  const c = { status: 'PendingAward', daysPending: 10, epCode: '020', ...o };
  return { ...c, ...enrich(c) };
};
const anyone = { email: 'a@x.gov' };
const specialist = { ...anyone, isALS: true, isBWN: true };

test('bucket priority: first match wins', () => {
  assert.equal(mk({ veteranFlash: 'Homeless', daysPending: 200 }).PL_Bucket, 1);
  assert.equal(mk({ daysPending: 126, specialMission: 'Blue Water Navy' }).PL_Bucket, 2);
  assert.equal(mk({ daysPending: 125, specialIssues: 'Nehmer - Blue Water Navy' }).PL_Bucket, 3);
  assert.equal(mk({ status: 'AwardCorrection' }).PL_Bucket, 4);
  assert.equal(mk({ epClaimLabel: 'Attorney Fee Memo' }).PL_Bucket, 5);
  assert.equal(mk({}).PL_Bucket, 6);
});

test('Purple Heart only counts on original claims (EP 110/010)', () => {
  assert.equal(mk({ epCode: '110', veteranFlash: 'Purple Heart' }).PL_Bucket, 1);
  assert.equal(mk({ epCode: '020', veteranFlash: 'Purple Heart' }).PL_Bucket, 6);
});

test('ALS is a whole-word match', () => {
  assert.equal(mk({ veteranFlash: 'Totals Verified' }).PL_ALS, false);
  assert.equal(mk({ specialIssues: 'ALS' }).PL_ALS, true);
});

test('order: bucket, then Days RO desc, then oldest Date of Claim', () => {
  const claims = [
    mk({ claimId: 'a', daysAssignedToRO: 50 }),
    mk({ claimId: 'b', daysAssignedToRO: 90, dateOfClaim: '2026-02-01' }),
    mk({ claimId: 'c', daysAssignedToRO: 90, dateOfClaim: '2026-01-01' }),
    mk({ claimId: 'd', daysAssignedToRO: 1, veteranFlash: 'Terminally Ill' }),
  ];
  assert.deepEqual([...claims].sort(compareClaims).map((c) => c.claimId), ['d', 'c', 'b', 'a']);
});

test('assigned, excluded and closed claims are never picked', () => {
  const claims = [mk({ claimId: 'a', userId: 'u' }), mk({ claimId: 'b', PL_Excluded: true }), mk({ claimId: 'c', status: 'Closed' })];
  assert.equal(pickNext(claims, anyone, 'gap'), null);
});

test('award return goes to GAPer/AUTHer of record, or anyone if none recorded', () => {
  const returned = mk({ claimId: 'r', status: 'AwardCorrection', gaperOfRecord: 'g@x.gov', autherOfRecord: 'u@x.gov' });
  assert.equal(pickNext([returned], anyone, 'gap'), null);
  assert.equal(pickNext([returned], { email: 'g@x.gov' }, 'gap').claimId, 'r');
  const open = mk({ claimId: 'o', status: 'AwardCorrection' });
  assert.equal(pickNext([open], anyone, 'gap').claimId, 'o');
});

test('atty fee: anyone can GAP, only authorizers can AUTH', () => {
  const gapFee = mk({ claimId: 'f', epClaimLabel: 'Attorney Fee Memo' });
  assert.equal(pickNext([gapFee], anyone, 'gap').claimId, 'f');
  const authFee = mk({ claimId: 'f', status: 'PendingAuth', veteranFlash: 'Potential Attorney Fee' });
  assert.equal(authFee.PL_Bucket, 5);
  assert.equal(pickNext([authFee], anyone, 'auth'), null);
  assert.equal(pickNext([authFee], { ...anyone, isAttyFeeAuthorizer: true }, 'auth').claimId, 'f');
});

test('GAP gets Awaiting Award and award returns; AUTH gets Awaiting Authorization', () => {
  const award = mk({ claimId: 'w', status: 'PendingAward' });
  const returned = mk({ claimId: 'r', status: 'AwardCorrection' });
  const auth = mk({ claimId: 'a', status: 'PendingAuth' });
  const rvsr = mk({ claimId: 'v', status: 'RVSRCorrection' });
  assert.equal(pickNext([award, auth, rvsr], anyone, 'gap').claimId, 'w');
  assert.equal(pickNext([auth, award], anyone, 'auth').claimId, 'a');
  assert.equal(pickNext([returned], anyone, 'gap').claimId, 'r');
  assert.equal(pickNext([returned], anyone, 'auth').claimId, 'r');
  assert.equal(pickNext([rvsr], anyone, 'auth'), null);
});

test('no caps: the highest bucket is always served first', () => {
  const claims = [mk({ claimId: 'a', veteranFlash: 'Homeless' }), mk({ claimId: 'b', veteranFlash: 'Homeless', daysAssignedToRO: 1 }), mk({ claimId: 'c' })];
  for (let i = 0; i < 3; i++) assert.equal(pickNext(claims, anyone, 'gap').PL_Bucket, 1);
});

test('award return auto-assigns to the person of record, else is up for grabs', () => {
  const base = mk({ claimId: 'x', status: 'PendingAuth' });
  const withRec = transition({ ...base, gaperOfRecord: 'g@x.gov', autherOfRecord: 'u@x.gov', userId: 'u@x.gov' }, 'ReturnForAwardCorrection');
  assert.equal(withRec.userId, 'g@x.gov');
  const none = transition({ ...base, userId: 'u@x.gov' }, 'ReturnForAwardCorrection');
  assert.equal(none.userId, null);
  assert.equal(pickNext([none], anyone, 'gap').claimId, 'x');
});

test('claim moves between GAPer and AUTHer of record across the whole cycle', () => {
  const g = { email: 'g@x.gov' };
  const u = { email: 'u@x.gov' };
  let c = assign(mk({ claimId: 'y' }), g, 'gap');
  assert.equal(advanceToAuth(c).userId, null);
  c = transition(c, 'GapComplete');
  assert.equal(c.status, 'PendingAuth');
  assert.equal(c.userId, null);
  c = assign(c, u, 'auth');
  c = transition(c, 'ReturnForAwardCorrection');
  assert.equal(c.userId, g.email);
  c = transition(c, 'CorrectionComplete');
  assert.equal(c.userId, u.email);
  c = transition(c, 'ReturnToRVSR');
  c = transition(c, 'CorrectionComplete');
  assert.equal(c.userId, g.email);
});

test('ALS and BWN claims only go to those processors', () => {
  const als = mk({ claimId: 'als', specialIssues: 'ALS' });
  const bwn = mk({ claimId: 'bwn', specialMission: 'Blue Water Navy', daysPending: 200 });
  assert.equal(pickNext([als, bwn], anyone, 'gap'), null);
  assert.equal(pickNext([als, bwn], { ...anyone, isALS: true }, 'gap').claimId, 'als');
  assert.equal(pickNext([als, bwn], { ...anyone, isBWN: true }, 'gap').claimId, 'bwn');
  assert.equal(pickNext([als, bwn], specialist, 'gap').claimId, 'als');
});

test('only accrued users get EP 165, and they still get other claims', () => {
  const accrued = mk({ claimId: 'acc', epCode: '165' });
  assert.equal(pickNext([accrued], anyone, 'gap'), null);
  assert.ok(pickNext([accrued], { ...anyone, isAccrued: true }, 'gap'));
  assert.ok(pickNext([mk({ epCode: '1650' })], anyone, 'gap'));
  assert.ok(pickNext([mk({ epCode: '110' })], { ...anyone, isAccrued: true }, 'gap'));
});

test('sensitivity level covers lower levels; MarkSensitive raises it and drops unqualified people', () => {
  const six = mk({ claimId: 's', sensitive: 6 });
  assert.equal(pickNext([six], anyone, 'gap'), null);
  assert.ok(pickNext([six], { ...anyone, sensitiveLevel: 7 }, 'gap'));
  const users = { 'g@x.gov': { sensitiveLevel: 6 } };
  const up = transition({ ...six, userId: 'g@x.gov', gaperOfRecord: 'g@x.gov' }, 'MarkSensitive', { users });
  assert.equal(up.sensitive, 7);
  assert.equal(up.userId, null);
  assert.equal(up.gaperOfRecord, null);
  assert.ok(transition(up, 'MarkSensitive').error);
  assert.equal(transition(mk({}), 'MarkSensitive').sensitive, 6);
});

test('self-auth: a self-auth GAPer keeps a self-auth claim; otherwise someone else authorizes', () => {
  const g = { email: 'g@x.gov', isSelfAuthorizer: true };
  const users = { [g.email]: g };
  const kept = transition(assign(mk({ claimId: 'k', selfAuth: true }), g, 'gap'), 'GapComplete', { users });
  assert.equal(kept.userId, g.email);
  assert.equal(kept.autherOfRecord, g.email);
  for (const [claim, gaper] of [[{ selfAuth: false }, g], [{ selfAuth: true }, { email: 'n@x.gov' }]]) {
    const done = transition(assign(mk(claim), gaper, 'gap'), 'GapComplete', { users: { [gaper.email]: gaper } });
    assert.equal(done.userId, null);
    assert.equal(pickNext([done], gaper, 'auth'), null);
    assert.ok(pickNext([done], anyone, 'auth'));
  }
});

test('state machine', () => {
  const c = mk({ status: 'PendingAuth' });
  const back = transition(c, 'ReturnForAwardCorrection');
  assert.equal(back.status, 'AwardCorrection');
  assert.equal(back.PL_reworkCount, 1);
  assert.equal(back.PL_Bucket, 4);
  assert.equal(transition(c, 'Authorize', { requiresConcurrence: true }).status, 'PendingConcur');
  assert.equal(transition(c, 'Authorize', { requiresConcurrence: false }).status, 'Closed');
  assert.ok(transition(c, 'ConcurApproved').error);
  assert.ok(transition(c, 'ExcludeClaim').error);
  assert.equal(transition(c, 'ExcludeClaim', { excludeReason: 'dup' }).PL_Excluded, true);
});
