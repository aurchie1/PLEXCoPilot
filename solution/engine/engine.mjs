// Reference implementation of rulesv1.2.json (enrich) + assignmentRulesv1.0.json (bucket + pick).
// The Power Automate flows must produce the same results; use this to test rule changes first.

export const BUCKET_LABELS = {
  1: 'ALS, Original Purple Heart [110, 010], Terminal, Homeless',
  2: 'Backlog > 125 days',
  3: 'BWN',
  4: 'Award return (GAPer/AUTHer of record)',
  5: 'Atty fee',
  6: 'All other',
};

export const TERMS = {
  als: ['Amyotrophic Lateral Sclerosis', 'ALS'],
  bwn: ['Blue Water Navy', 'Blue Water Agent Orange', 'BWN', 'Nehmer'],
  homeless: ['Homeless'],
  purpleHeart: ['Purple Heart'],
  terminal: ['Terminally Ill'],
  attyFee: ['Private Attorney - Fees Payable', 'Potential Attorney Fee'],
};

export const CONFIG = { backlogDays: 125 };

const lc = (s) => String(s ?? '').toLowerCase();
const containsAny = (text, terms) => terms.some((t) => lc(text).includes(lc(t)));
const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const wordAny = (text, terms) =>
  terms.some((t) => new RegExp(`(^|[^a-z0-9])${esc(lc(t))}($|[^a-z0-9])`).test(lc(text)));

export function enrich(c, terms = TERMS, cfg = CONFIG) {
  const flash = c.veteranFlash ?? '';
  const issues = c.specialIssues ?? '';
  const mission = c.specialMission ?? '';
  const flags = {
    PL_ALS: wordAny(flash, terms.als) || wordAny(issues, terms.als),
    PL_BWN: containsAny(flash, terms.bwn) || containsAny(issues, terms.bwn) || containsAny(mission, terms.bwn),
    PL_Homeless: containsAny(flash, terms.homeless),
    PL_Terminal: containsAny(flash, terms.terminal),
    PL_PurpleHeartOriginal:
      ['110', '010'].includes(String(c.epCode)) && (containsAny(flash, terms.purpleHeart) || containsAny(issues, terms.purpleHeart)),
    PL_AttyFee: lc(c.epClaimLabel) === 'attorney fee memo' || containsAny(flash, terms.attyFee),
    PL_Backlog: Number(c.daysPending) > cfg.backlogDays,
  };
  return { ...flags, PL_Bucket: bucketOf(flags, c.status) };
}

// First match wins, so a claim is in exactly one bucket.
export function bucketOf(f, status) {
  if (f.PL_ALS || f.PL_PurpleHeartOriginal || f.PL_Terminal || f.PL_Homeless) return 1;
  if (f.PL_Backlog) return 2;
  if (f.PL_BWN) return 3;
  if (status === 'AwardCorrection') return 4;
  if (f.PL_AttyFee) return 5;
  return 6;
}

// Sensitivity and specialty limits apply in every bucket and phase. A level covers itself and lower.
export function qualified(c, user) {
  if (Number(c.sensitive ?? 0) > Number(user.sensitiveLevel ?? 0)) return false;
  if (c.PL_ALS && !user.isALS) return false;
  if (c.PL_BWN && !user.isBWN) return false;
  if (String(c.epCode) === '165' && !user.isAccrued) return false;
  return true;
}

export function eligibleFor(c, user, phase) {
  if (c.PL_Excluded || c.userId || !PHASE_STATUSES[phase]?.includes(c.status)) return false;
  if (!qualified(c, user)) return false;
  if (phase === 'gap' && user.canGap === false) return false;
  if (phase === 'auth') {
    if (user.canAuth === false) return false;
    // Nobody authorizes their own GAP unless both they and the claim are self-auth.
    if (c.status === 'PendingAuth' && c.gaperOfRecord === user.email && !(c.selfAuth && user.isSelfAuthorizer)) return false;
  }
  if (c.PL_Bucket === 4) {
    const noRecord = !c.gaperOfRecord && !c.autherOfRecord;
    if (!noRecord && c.gaperOfRecord !== user.email && c.autherOfRecord !== user.email) return false;
  }
  if (c.PL_Bucket === 5 && phase === 'auth' && !user.isAttyFeeAuthorizer) return false;
  return true;
}

// Bucket first, then Days Assigned to RO desc, then oldest Date of Claim, then claimId.
export function compareClaims(a, b) {
  const num = (v) => (v == null || v === '' ? -Infinity : Number(v));
  const days = num(b.daysAssignedToRO) - num(a.daysAssignedToRO);
  return (
    a.PL_Bucket - b.PL_Bucket ||
    (Number.isNaN(days) ? 0 : days) ||
    String(a.dateOfClaim ?? '9999').localeCompare(String(b.dateOfClaim ?? '9999')) ||
    String(a.claimId).localeCompare(String(b.claimId))
  );
}

// GAP also works claims an authorizer returned for award correction.
const PHASE_STATUSES = { gap: ['PendingAward', 'AwardCorrection'], auth: ['PendingAuth', 'AwardCorrection'] };

// Orders self-auth claims within a bucket at GAP: -1 first, 0 normal, 1 last.
function selfAuthRank(c, user, phase) {
  if (phase !== 'gap' || !c.selfAuth || c.status !== 'PendingAward') return 0;
  if (!user.isSelfAuthorizer || (c.PL_Bucket === 5 && !user.isAttyFeeAuthorizer)) return 1;
  return user.canAuth === true ? 0 : -1;
}

export function pickNext(claims, user, phase) {
  const order = (a, b) =>
    a.PL_Bucket - b.PL_Bucket || selfAuthRank(a, user, phase) - selfAuthRank(b, user, phase) || compareClaims(a, b);
  return claims.filter((c) => eligibleFor(c, user, phase)).sort(order)[0] ?? null;
}

// The first assignment in a phase sets the GAPer / AUTHer of record.
export function assign(c, user, phase) {
  const record = phase === 'gap' ? 'gaperOfRecord' : 'autherOfRecord';
  return { ...c, userId: user.email, [record]: c[record] || user.email };
}

// Who holds a claim when it enters a work queue; null means up for grabs.
function ownerFor(status, c) {
  if (status === 'PendingConcur') return null;
  if (status === 'PendingAward') return c.gaperOfRecord || null;
  if (status === 'AwardCorrection') return c.gaperOfRecord || c.autherOfRecord || null;
  if (status === 'PendingAuth') return c.autherOfRecord || null;
  return c.userId;
}

// A self-authorizer who GAPs a self-auth claim becomes its AUTHer of record.
function keepForSelfAuth(c, users) {
  const gaper = users[c.gaperOfRecord];
  if (!c.selfAuth || !gaper?.isSelfAuthorizer || !qualified(c, gaper)) return c;
  if (c.PL_Bucket === 5 && !gaper.isAttyFeeAuthorizer) return c;
  return { ...c, autherOfRecord: c.gaperOfRecord };
}

// Ingestion can also report GAP completion as a lifecycle phase change to Awaiting Authorization.
export function advanceToAuth(c, users = {}, now = new Date().toISOString()) {
  if (c.status !== 'PendingAward') return c;
  const next = keepForSelfAuth({ ...c, status: 'PendingAuth', PL_currentStatusTime: now }, users);
  return { ...next, userId: ownerFor(next.status, next) };
}

// Raises 0 -> 6 -> 7 and removes anyone on the claim who lacks the new level.
function markSensitive(c, users) {
  const level = { 0: 6, 6: 7 }[Number(c.sensitive ?? 0)];
  if (!level) return { error: 'claim is already at sensitivity level 7' };
  const next = { ...c, sensitive: level };
  for (const k of ['userId', 'gaperOfRecord', 'autherOfRecord']) {
    if (next[k] && Number(users[next[k]]?.sensitiveLevel ?? 0) < level) next[k] = null;
  }
  return next;
}

// ---- state machine (rulesv1.2.json stateMachines.assignmentStatus) ----
const T = {
  'PendingAward|GapComplete': 'PendingAuth',
  'PendingAward|ReturnToRVSR': 'RVSRCorrection',
  'PendingAuth|ReturnToRVSR': 'RVSRCorrection',
  'RVSRCorrection|CorrectionComplete': 'PendingAward',
  'PendingAuth|ReturnForAwardCorrection': 'AwardCorrection',
  'AwardCorrection|CorrectionComplete': 'PendingAuth',
  'PendingConcur|ConcurApproved': 'Closed',
  'PendingConcur|ConcurDenied': 'PendingAuth',
  'PendingConcur|ReturnToRVSR': 'RVSRCorrection',
  'PendingConcur|ReturnForAwardCorrection': 'AwardCorrection',
  'PendingAuth|ContinueAtAuth': 'ContinuedAtAuth',
};
const REWORK = new Set(['RVSRCorrection', 'AwardCorrection']);

export function transition(c, card, input = {}, now = new Date().toISOString()) {
  if (card === 'ExcludeClaim') {
    if (!input.excludeReason) return { error: 'excludeReason is required' };
    return { ...c, PL_Excluded: true, PL_ExcludedReason: input.excludeReason };
  }
  if (card === 'MarkSensitive') return markSensitive(c, input.users ?? {});
  let to;
  if (c.status === 'PendingAuth' && (card === 'Authorize' || card === 'ContinueAtAuth')) {
    if (typeof input.requiresConcurrence !== 'boolean') return { error: 'requiresConcurrence is required' };
    to = input.requiresConcurrence ? 'PendingConcur' : card === 'Authorize' ? 'Closed' : 'ContinuedAtAuth';
  } else if (c.status === 'PendingConcur' && card === 'ConcurApproved' && c.PL_ContinueRequested) {
    to = 'ContinuedAtAuth';
  } else {
    to = T[`${c.status}|${card}`];
  }
  if (!to) return { error: `${card} is not allowed from ${c.status}` };
  let next = { ...c, status: to, PL_currentStatusTime: now, PL_ContinueRequested: card === 'ContinueAtAuth' };
  if (REWORK.has(to)) {
    next.PL_reworkIndicated = true;
    next.PL_reworkCount = (c.PL_reworkCount ?? 0) + 1;
  }
  if ((card === 'Authorize' || card === 'ContinueAtAuth') && input.user) next.autherOfRecord = input.user;
  if (card === 'GapComplete') {
    if (input.user) next.gaperOfRecord ||= input.user;
    next = keepForSelfAuth(next, input.users ?? {});
  }
  next.userId = ownerFor(to, next);
  next.PL_Bucket = bucketOf(next, to);
  return next;
}
