// Usage: node simulate.mjs <WorkQueueExport.csv>
// Buckets every claim in a work queue export and prints counts plus the first claims in pick order.
import { readFileSync } from 'node:fs';
import { enrich, compareClaims, BUCKET_LABELS } from './engine.mjs';

function parseCsv(text) {
  const rows = [];
  let row = [], f = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"' && text[i + 1] === '"') { f += '"'; i++; }
      else if (ch === '"') q = false;
      else f += ch;
    } else if (ch === '"') q = true;
    else if (ch === ',') { row.push(f); f = ''; }
    else if (ch === '\n') { row.push(f.replace(/\r$/, '')); rows.push(row); row = []; f = ''; }
    else f += ch;
  }
  if (f || row.length) { row.push(f); rows.push(row); }
  return rows;
}

const STATUS = { 'Awaiting Award': 'PendingAward', 'Awaiting Authorization': 'PendingAuth' };
const [h, ...data] = parseCsv(readFileSync(process.argv[2], 'utf8').replace(/^\uFEFF/, '')).filter((r) => r.length > 1);
const col = (r, n) => (r[h.indexOf(n)] ?? '').trim();
const isoDate = (s) => { const m = s.match(/(\d+)\/(\d+)\/(\d+)/); return m ? `${m[3]}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}` : null; };

const claims = data.map((r) => {
  const c = {
    claimId: col(r, 'Claim ID'),
    status: STATUS[col(r, 'Lifecycle Phase')] ?? null,
    epCode: col(r, 'EP Code'),
    epClaimLabel: col(r, 'EP Claim Label'),
    daysPending: Number(col(r, 'Days Pending')) || 0,
    daysAssignedToRO: col(r, 'Days Assigned to RO') === '' ? null : Number(col(r, 'Days Assigned to RO')),
    dateOfClaim: isoDate(col(r, 'Date of Claim')),
    veteranFlash: col(r, 'Veteran Flash'),
    specialIssues: col(r, 'Special Issues'),
    specialMission: col(r, 'Special Mission'),
    selfAuth: col(r, 'Self Auth Eligible') === 'Yes',
  };
  return { ...c, ...enrich(c) };
});

const counts = {};
for (const c of claims) counts[c.PL_Bucket] = (counts[c.PL_Bucket] ?? 0) + 1;
console.log(`${claims.length} claims`);
for (const b of Object.keys(BUCKET_LABELS)) console.log(`  ${b}. ${BUCKET_LABELS[b]}: ${counts[b] ?? 0}`);
console.log('First 10 in pick order:');
for (const c of [...claims].sort(compareClaims).slice(0, 10))
  console.log(`  bucket ${c.PL_Bucket}  RO days ${c.daysAssignedToRO}  ${c.dateOfClaim}  ${c.claimId}`);
