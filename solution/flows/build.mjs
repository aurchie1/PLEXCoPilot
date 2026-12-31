// Generates the importable Power Platform solution zip. Usage: node build.mjs
import { mkdirSync, writeFileSync } from 'node:fs';
import { crc32 } from 'node:zlib';
import { fileURLToPath } from 'node:url';

const SITE = 'https://dvagov.sharepoint.com/sites/PLEX';
const CONNECTION = 'mr_sharedsharepointonline_4ca9e';
const VERSION = '1.0.0.19';
const API = '/providers/Microsoft.PowerApps/apis/shared_sharepointonline';
const AUTH = { value: "@json(decodeBase64(triggerOutputs().headers['X-MS-APIM-Tokens']))['$ConnectionKey']", type: 'Raw' };

// ---- action helpers ----
const steps = (actions) => {
  let previous;
  for (const [name, a] of Object.entries(actions)) {
    a.runAfter = previous ? { [previous]: ['Succeeded'] } : {};
    previous = name;
  }
  return actions;
};
const connector = (operationId, parameters) => ({
  type: 'OpenApiConnection',
  inputs: { host: { apiId: API, connectionName: 'shared_sharepointonline', operationId }, parameters, authentication: AUTH },
});
// "Send an HTTP request to SharePoint" is part of the standard connector and, unlike Update item, can clear fields.
const sp = (method, uri, body, merge) => {
  const headers = { Accept: 'application/json;odata=nometadata' };
  if (body) headers['Content-Type'] = 'application/json;odata=nometadata';
  if (merge) Object.assign(headers, { 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' });
  if (method === 'DELETE') headers['IF-MATCH'] = '*';
  return connector('HttpRequest', {
    dataset: SITE,
    'parameters/method': method,
    'parameters/uri': uri,
    'parameters/headers': headers,
    ...(body && { 'parameters/body': body }),
  });
};
const items = (list, query) => sp('GET', `_api/web/lists/getbytitle('${list}')/items?${query}`);
const itemsWhere = (list, filterExpr, query) =>
  sp('GET', `@concat('_api/web/lists/getbytitle(''${list}'')/items?$filter=', encodeUriComponent(${filterExpr}), '&${query}')`);
const merge = (idExpr, bodyExpr, etagExpr) => {
  const action = sp('POST', `@concat('_api/web/lists/getbytitle(''PLEX_ClaimAssignments'')/items(', ${idExpr}, ')')`, `@string(${bodyExpr})`, true);
  if (etagExpr) action.inputs.parameters['parameters/headers']['IF-MATCH'] = `@${etagExpr}`;
  return action;
};
const history = () => sp('POST', "_api/web/lists/getbytitle('PLEX_StatusHistory')/items", "@string(outputs('History'))");
const minutesSince = (value) => `div(sub(ticks(utcNow()), ticks(coalesce(${value}, utcNow()))), 600000000)`;
// Performance measures taken from the assignment as it was before the action. Needs Cfg_LeaseMinutes.
const metrics = (c, team) => {
  const start = `${c}?['PL_LeaseStart']`;
  const since = `${c}?['PL_currentStatusTime']`;
  const leased = `and(not(empty(${start})), not(equals(${c}?['PL_Returned'], true)), or(equals(${c}?['PL_assignmentStatus'], 'PendingAward'), equals(${c}?['PL_assignmentStatus'], 'PendingAuth'), equals(${c}?['PL_assignmentStatus'], 'PendingConcur')))`;
  return {
    ActionTime: '@utcNow()',
    Holder: `@${c}?['UserId']`,
    ActorTeam: `@${team}`,
    Bucket: `@${c}?['PL_Bucket']`,
    MinutesInStatus: `@if(empty(${since}), null, ${minutesSince(since)})`,
    MinutesHeld: `@if(empty(${start}), null, ${minutesSince(start)})`,
    LeaseMinutesLeft: `@if(${leased}, sub(int(${cfg('LeaseMinutes', 60)}), ${minutesSince(start)}), null)`,
    ReworkCount: `@${c}?['PL_reworkCount']`,
    DaysPending: `@${c}?['DaysPending']`,
    SelfAuth: `@${c}?['PL_SelfAuth']`,
  };
};
const compose = (inputs) => ({ type: 'Compose', inputs });
const where = (from, condition) => ({ type: 'Query', inputs: { from: `@${from}`, where: `@${condition}` } });
const when = (expr, actions) => ({ type: 'If', expression: { equals: [`@${expr}`, true] }, actions: steps(actions) });
const findUser = (emailExpr) =>
  where("body('Get_users')?['value']", `and(not(empty(item()?['UserEmail'])), equals(toLower(item()?['UserEmail']), toLower(coalesce(${emailExpr}, ''))))`);

const INPUT = {
  text: (title) => ({ title, type: 'string', 'x-ms-dynamically-added': true, 'x-ms-content-hint': 'TEXT' }),
  boolean: (title) => ({ title, type: 'boolean', 'x-ms-dynamically-added': true, 'x-ms-content-hint': 'BOOLEAN' }),
};
const powerApps = (properties) => ({
  manual: { type: 'Request', kind: 'PowerAppV2', inputs: { schema: { type: 'object', properties, required: [] } } },
});
const respond = (fields) => {
  const properties = {};
  const body = {};
  for (const [name, [type, value]] of Object.entries(fields)) {
    properties[name] = { title: name, type, 'x-ms-dynamically-added': true };
    body[name] = value;
  }
  return { type: 'Response', kind: 'PowerApp', inputs: { statusCode: 200, body, schema: { type: 'object', properties } } };
};

const LABELS = {
  0: '',
  1: 'ALS, Original Purple Heart, Terminal, Homeless',
  2: 'Backlog > 125 days',
  3: 'BWN',
  4: 'Award return',
  5: 'Atty fee',
  6: 'All other',
};
// PL_Returned marks a claim dropped without an assignee; it is queued like an award return.
const bucketExpr = (c, status, returned = `${c}?['PL_Returned']`) =>
  `if(or(equals(${c}?['PL_ALS'], true), equals(${c}?['PL_PurpleHeartOriginal'], true), equals(${c}?['PL_Terminal'], true), equals(${c}?['PL_Homeless'], true)), 1, if(equals(${c}?['PL_Backlog'], true), 2, if(equals(${c}?['PL_BWN'], true), 3, if(or(equals(${status}, 'AwardCorrection'), equals(${returned}, true)), 4, if(equals(${c}?['PL_AttyFee'], true), 5, 6)))))`;

// Settings live in PLEX_Config so power users can change them from the app.
const configActions = (keys) => ({
  Get_config: items('PLEX_Config', '$top=100'),
  ...Object.fromEntries(keys.map((k) => [`Cfg_${k}`, where("body('Get_config')?['value']", `equals(item()?['Title'], '${k}')`)])),
});
const cfg = (key, fallback) => `coalesce(first(body('Cfg_${key}'))?['Value'], '${fallback}')`;
const touchUser = (user) =>
  sp('POST', `@concat('_api/web/lists/getbytitle(''PLEX_Users'')/items(', ${user}?['Id'], ')')`, "@string(outputs('Activity'))", true);
const level = (x) => `int(coalesce(${x}, '0'))`;
const flag = (c, f, u, q) => `or(not(equals(${c}?['${f}'], true)), equals(${u}?['${q}'], true))`;
// The GAPer keeps a self-auth claim only if they are a self-authorizer and qualified for it.
const selfAuthKeep = (c, g) =>
  `and(equals(${c}?['PL_SelfAuth'], true), equals(${g}?['IsSelfAuthorizer'], true), greaterOrEquals(${level(`${g}?['SensitiveLevel']`)}, ${level(`${c}?['PL_Sensitive']`)}), ${flag(c, 'PL_ALS', g, 'IsALS')}, ${flag(c, 'PL_BWN', g, 'IsBWN')}, ${flag(c, 'PL_Accrued', g, 'IsAccrued')}, or(not(equals(${c}?['PL_Bucket'], 5)), equals(${g}?['IsAttyFeeAuthorizer'], true)))`;
const orNull = (x) => `if(empty(${x}), null, ${x})`;

// ---- PickNextClaim ----
function pickNextClaim() {
  const phase = "toLower(triggerBody()?['text_2'])";
  const selfOnly = `equals(${phase}, 'selfauth')`;
  const concur = `equals(${phase}, 'concur')`;
  const gap = `or(equals(${phase}, 'gap'), ${selfOnly})`;
  const me = "outputs('Me')";
  const email = `replace(triggerBody()?['text'], '''', '''''')`;
  const can = `if(${gap}, and(not(equals(${me}?['CanGap'], false)), or(not(${selfOnly}), equals(${me}?['IsSelfAuthorizer'], true))), if(${concur}, equals(${me}?['IsAssistantCoach'], true), and(equals(${phase}, 'auth'), not(equals(${me}?['CanAuth'], false)))))`;
  const mine = (field) => `${field} eq ''', ${email}, '''`;
  const notOwnGap = `(PL_assignmentStatus ne ''PendingAuth'' or PL_GAPerOfRecord eq null or PL_GAPerOfRecord ne ''', ${email}, ''''`;
  // `narrow` limits the query to self-auth awards. The veteran's other claims are not narrowed.
  const filterFor = (narrow) => [
    `'PL_Excluded ne 1 and UserId eq null and PL_Bucket ne null'`,
    `if(${narrow}, ' and PL_SelfAuth eq 1 and PL_assignmentStatus eq ''PendingAward''', if(${gap},  ' and (PL_assignmentStatus eq ''PendingAward'' or PL_assignmentStatus eq ''AwardCorrection'')', if(${concur}, ' and PL_assignmentStatus eq ''PendingConcur''', ' and (PL_assignmentStatus eq ''PendingAuth'' or PL_assignmentStatus eq ''AwardCorrection'')')))`,
    // A coach's reassignment must not come back to the person it was taken from.
    `concat(' and (PL_ReassignedFrom eq null or PL_ReassignedFrom ne ''', ${email}, ''')')`,
    // Nobody concurs on their own work.
    `if(${concur}, concat(' and (PL_GAPerOfRecord eq null or PL_GAPerOfRecord ne ''', ${email}, ''') and (PL_AuthOfRecord eq null or PL_AuthOfRecord ne ''', ${email}, ''')'), concat(' and (PL_Bucket ne 4 or ${mine('PL_GAPerOfRecord')} or ${mine('PL_AuthOfRecord')} or (PL_GAPerOfRecord eq null and PL_AuthOfRecord eq null))'))`,
    // A self-auth request must be one the GAPer can also authorize.
    `if(and(or(equals(${phase}, 'auth'), ${narrow}), not(equals(${me}?['IsAttyFeeAuthorizer'], true))), ' and PL_Bucket ne 5', '')`,
    `if(equals(${level(`${me}?['SensitiveLevel']`)}, 7), '', if(equals(${level(`${me}?['SensitiveLevel']`)}, 6), ' and PL_Sensitive ne ''7''', ' and (PL_Sensitive eq ''0'' or PL_Sensitive eq null)'))`,
    `if(equals(${me}?['IsALS'], true), '', ' and PL_ALS ne 1')`,
    `if(equals(${me}?['IsBWN'], true), '', ' and PL_BWN ne 1')`,
    `if(equals(${me}?['IsAccrued'], true), '', ' and PL_Accrued ne 1')`,
    `if(equals(${phase}, 'auth'), concat(' and ${notOwnGap}, if(equals(${me}?['IsSelfAuthorizer'], true), ' or PL_SelfAuth eq 1)', ')')), '')`,
    `if(${can}, '', ' and Id eq 0')`,
    `if(empty(outputs('Reason')), '', ' and Id eq 0')`,
  ];
  const on = (key) => `equals(toLower(${cfg(key, 'No')}), 'yes')`;
  const atCap = (held, key, fallback) => `greaterOrEquals(length(body('${held}')), int(${cfg(key, fallback)}))`;
  const reason = `if(and(${gap}, ${on('AuthWorkOnly')}), 'The station is on authorization work only', if(and(not(${gap}), ${on('GapWorkOnly')}), 'The station is on GAP work only', if(and(${gap}, ${atCap('Gap_held', 'GapCap', 3)}), 'You are at your GAP claim limit', if(and(or(not(${gap}), equals(${me}?['CanAuth'], true)), ${atCap('Open_held', 'TotalCap', 5)}), 'You are at your total claim limit', ''))))`;
  const claim = "outputs('Claim')";
  // Within the best claim's bucket, GAP steers self-auth claims to self-authorizers who are not authorizers,
  // since keeping one saves an authorizer touch. Authorizing self-authorizers keep the normal order,
  // and everyone else gets self-auth claims only when the bucket has nothing else.
  const best = "outputs('Best')";
  const keeps = `and(equals(${me}?['IsSelfAuthorizer'], true), or(not(equals(${best}?['PL_Bucket'], 5)), equals(${me}?['IsAttyFeeAuthorizer'], true)))`;
  const prefer = `if(equals(${phase}, 'gap'), if(${keeps}, if(equals(${me}?['CanAuth'], true), ' and Id eq 0', ' and PL_SelfAuth eq 1 and PL_assignmentStatus eq ''PendingAward'''), ' and (PL_SelfAuth ne 1 or PL_assignmentStatus ne ''PendingAward'')'), ' and Id eq 0')`;
  const order = '$orderby=PL_Bucket asc,DaysAssignedToRO desc,DateOfClaim asc,ClaimId asc&$top=1';
  const record = (c, field, applies) =>
    `@if(and(${applies}, empty(${c}?['${field}'])), triggerBody()?['text'], ${c}?['${field}'])`;
  const pickFields = (c) => ({
    UserId: "@triggerBody()?['text']",
    AssignedTo: "@triggerBody()?['text_1']",
    PL_GAPAssigned: `@if(${gap}, triggerBody()?['text'], ${c}?['PL_GAPAssigned'])`,
    PL_AUTHAssigned: `@if(equals(${phase}, 'auth'), triggerBody()?['text'], ${c}?['PL_AUTHAssigned'])`,
    PL_GAPerOfRecord: record(c, 'PL_GAPerOfRecord', gap),
    PL_AuthOfRecord: record(c, 'PL_AuthOfRecord', `equals(${phase}, 'auth')`),
    PL_LeaseStart: '@utcNow()',
  });
  const pickHistory = (c) => ({
    Title: `@${c}?['Title']`,
    ClaimId: `@${c}?['ClaimId']`,
    FromStatus: `@${c}?['PL_assignmentStatus']`,
    ToStatus: `@${c}?['PL_assignmentStatus']`,
    Card: `@concat('picked ', ${phase})`,
    ChangedBy: "@triggerBody()?['text']",
    ...metrics(c, `${me}?['Team']`),
  });
  const found = `not(empty(${claim}))`;
  const flow = {
    triggers: powerApps(
      { text: INPUT.text('userEmail'), text_1: INPUT.text('userDisplayName'), text_2: INPUT.text('phase') }),
    actions: steps({
      Get_users: items('PLEX_Users', '$top=5000'),
      Find_me: findUser("triggerBody()?['text']"),
      Me: compose("@first(body('Find_me'))"),
      ...configActions(['GapCap', 'TotalCap', 'GapWorkOnly', 'AuthWorkOnly', 'LeaseMinutes']),
      Get_held: itemsWhere('PLEX_ClaimAssignments', `concat('UserId eq ''', ${email}, '''')`, '$top=500'),
      Open_held: where("body('Get_held')?['value']", "and(not(equals(item()?['PL_Excluded'], true)), contains(',PendingAward,PendingAuth,AwardCorrection,PendingConcur,', concat(',', coalesce(item()?['PL_assignmentStatus'], 'none'), ',')))"),
      Gap_held: where("body('Open_held')", "equals(item()?['PL_assignmentStatus'], 'PendingAward')"),
      Reason: compose(`@${reason}`),
      Filter: compose(`@concat(${filterFor(selfOnly).join(', ')})`),
      Sibling_filter: compose(`@concat(${filterFor('false').join(', ')})`),
      Get_candidate: itemsWhere('PLEX_ClaimAssignments', "outputs('Filter')", order),
      Best: compose("@first(body('Get_candidate')?['value'])"),
      Prefer: compose(`@${prefer}`),
      Get_preferred: itemsWhere('PLEX_ClaimAssignments', `concat(outputs('Filter'), ' and PL_Bucket eq ', string(coalesce(${best}?['PL_Bucket'], 0)), outputs('Prefer'))`, order),
      Claim: compose(`@coalesce(first(body('Get_preferred')?['value']), ${best})`),
      If_found: when(found, {
        // The write fails with 412 if another user took the claim since this read, so nobody gets the same claim twice.
        Fresh: connector('HttpRequest', {
          dataset: SITE,
          'parameters/method': 'GET',
          'parameters/uri': `@concat('_api/web/lists/getbytitle(''PLEX_ClaimAssignments'')/items(', ${claim}?['Id'], ')')`,
          'parameters/headers': { Accept: 'application/json;odata=minimalmetadata' },
        }),
        Fields: compose(pickFields(claim)),
        Assign_claim: merge(`${claim}?['Id']`, "outputs('Fields')", "body('Fresh')?['odata.etag']"),
        If_known_user: when(`not(empty(${me}))`, {
          Activity: compose({ LastAction: '@utcNow()' }),
          Record_activity: touchUser(me),
        }),
        History: compose(pickHistory(claim)),
        Add_history: history(),
      }),
      // A veteran's other claims the picker qualifies for come with it, even past the caps.
      If_siblings: when(found, {
        Get_siblings: itemsWhere('PLEX_ClaimAssignments', `concat(outputs('Sibling_filter'), ' and VeteranKey eq ''', replace(coalesce(${claim}?['VeteranKey'], '#none'), '''', ''''''), ''' and Id ne ', string(${claim}?['Id']))`, '$top=50'),
        Each_sibling: {
          type: 'Foreach',
          foreach: "@body('Get_siblings')?['value']",
          runtimeConfiguration: { concurrency: { repetitions: 1 } },
          actions: steps({
            Fresh_sibling: connector('HttpRequest', {
              dataset: SITE,
              'parameters/method': 'GET',
              'parameters/uri': "@concat('_api/web/lists/getbytitle(''PLEX_ClaimAssignments'')/items(', items('Each_sibling')?['Id'], ')')",
              'parameters/headers': { Accept: 'application/json;odata=minimalmetadata' },
            }),
            If_free: when("empty(body('Fresh_sibling')?['UserId'])", {
              Sibling_fields: compose(pickFields("items('Each_sibling')")),
              Assign_sibling: merge("items('Each_sibling')?['Id']", "outputs('Sibling_fields')", "body('Fresh_sibling')?['odata.etag']"),
              Sibling_history: compose(pickHistory("items('Each_sibling')")),
              Add_sibling_history: sp('POST', "_api/web/lists/getbytitle('PLEX_StatusHistory')/items", "@string(outputs('Sibling_history'))"),
            }),
          }),
        },
      }),
      Labels: compose(LABELS),
      Respond: respond({
        found: ['boolean', `@${found}`],
        claimId: ['string', `@coalesce(${claim}?['ClaimId'], '')`],
        assignmentId: ['string', `@coalesce(${claim}?['Title'], '')`],
        bucket: ['number', `@coalesce(${claim}?['PL_Bucket'], 0)`],
        // When nothing is found this carries the reason, so the app's flow signature is unchanged.
        bucketLabel: ['string', `@if(${found}, outputs('Labels')?[string(coalesce(${claim}?['PL_Bucket'], 0))], outputs('Reason'))`],
      }),
    }),
  };
  // A sibling taken by someone else mid-run must not lose the caller the claim they already have.
  flow.actions.Labels.runAfter = { If_siblings: ['Succeeded', 'Failed'] };
  return flow;
}

// ---- ReassignClaim ----
// A coach moves a claim, with the veteran's other claims at the same stage, to another person.
function reassignClaim() {
  const c = "outputs('Claim')";
  const to = "outputs('To')";
  const newEmail = `${to}?['UserEmail']`;
  const same = (a) => `equals(toLower(coalesce(${a}, '')), toLower(coalesce(${newEmail}, 'none')))`;
  const status = `coalesce(${c}?['PL_assignmentStatus'], 'none')`;
  const gapSide = `contains(',PendingAward,AwardCorrection,RVSRCorrection,', concat(',', ${status}, ','))`;
  const auth = `equals(${status}, 'PendingAuth')`;
  const concur = `equals(${status}, 'PendingConcur')`;
  const stage = `if(${gapSide}, ',PendingAward,AwardCorrection,RVSRCorrection,', concat(',', ${status}, ','))`;
  const x = 'item()';
  const qualified = `and(if(${gapSide}, not(equals(${to}?['CanGap'], false)), if(${auth}, not(equals(${to}?['CanAuth'], false)), equals(${to}?['IsAssistantCoach'], true))), ${flag(x, 'PL_ALS', to, 'IsALS')}, ${flag(x, 'PL_BWN', to, 'IsBWN')}, ${flag(x, 'PL_Accrued', to, 'IsAccrued')}, greaterOrEquals(${level(`${to}?['SensitiveLevel']`)}, ${level(`${x}?['PL_Sensitive']`)}), or(not(and(${auth}, equals(${x}?['PL_Bucket'], 5))), equals(${to}?['IsAttyFeeAuthorizer'], true)), or(not(${auth}), not(${same(`${x}?['PL_GAPerOfRecord']`)}), and(equals(${x}?['PL_SelfAuth'], true), equals(${to}?['IsSelfAuthorizer'], true))), or(not(${concur}), and(not(${same(`${x}?['PL_GAPerOfRecord']`)}), not(${same(`${x}?['PL_AuthOfRecord']`)}))))`;
  const error = `if(empty(${c}), 'assignment not found', if(empty(${to}), 'that person is not in PLEX_Users', if(not(or(${gapSide}, ${auth}, ${concur})), 'the claim is not open for work', if(${same(`${c}?['UserId']`)}, 'choose a different person', if(greater(length(body('Unqualified')), 0), concat('not qualified for claim ', join(body('Unqualified_ids'), ', ')), '')))))`;
  const ok = "empty(outputs('Error'))";
  const row = "items('Each_claim')";
  const set = (applies, field) => `@if(${applies}, ${newEmail}, ${row}?['${field}'])`;

  return {
    triggers: powerApps(
      { text: INPUT.text('assignmentId'), text_1: INPUT.text('toEmail'), text_2: INPUT.text('userEmail') }),
    actions: steps({
      ...configActions(['LeaseMinutes']),
      Get_assignment: itemsWhere('PLEX_ClaimAssignments', "concat('Title eq ''', replace(triggerBody()?['text'], '''', ''''''), '''')", '$top=1'),
      Claim: compose("@first(body('Get_assignment')?['value'])"),
      Get_users: items('PLEX_Users', '$top=5000'),
      Find_to: findUser("triggerBody()?['text_1']"),
      To: compose("@first(body('Find_to'))"),
      Find_actor: findUser("triggerBody()?['text_2']"),
      Get_veteran: itemsWhere('PLEX_ClaimAssignments', `if(empty(${c}?['VeteranKey']), concat('Id eq ', string(coalesce(${c}?['Id'], 0))), concat('VeteranKey eq ''', replace(coalesce(${c}?['VeteranKey'], ''), '''', ''''''), ''''))`, '$top=100'),
      Group: where("body('Get_veteran')?['value']", `and(not(equals(item()?['PL_Excluded'], true)), contains(${stage}, concat(',', coalesce(item()?['PL_assignmentStatus'], 'none'), ',')))`),
      Unqualified: where("body('Group')", `not(${qualified})`),
      Unqualified_ids: { type: 'Select', inputs: { from: "@body('Unqualified')", select: "@item()?['ClaimId']" } },
      Error: compose(`@${error}`),
      If_allowed: when(ok, {
        Each_claim: {
          type: 'Foreach',
          foreach: "@body('Group')",
          runtimeConfiguration: { concurrency: { repetitions: 1 } },
          actions: steps({
            Fields: compose({
              UserId: `@${newEmail}`,
              AssignedTo: `@${to}?['Title']`,
              PL_LeaseStart: '@utcNow()',
              PL_Returned: false,
              PL_GAPAssigned: set(gapSide, 'PL_GAPAssigned'),
              PL_GAPerOfRecord: set(gapSide, 'PL_GAPerOfRecord'),
              PL_AUTHAssigned: set(auth, 'PL_AUTHAssigned'),
              PL_AuthOfRecord: set(auth, 'PL_AuthOfRecord'),
              // Pick Next never offers the claim back to this person.
              PL_ReassignedFrom: `@if(or(empty(${row}?['UserId']), ${same(`${row}?['UserId']`)}), ${row}?['PL_ReassignedFrom'], ${row}?['UserId'])`,
            }),
            Reassign: merge(`${row}?['Id']`, "outputs('Fields')"),
            History: compose({
              Title: `@${row}?['Title']`,
              ClaimId: `@${row}?['ClaimId']`,
              FromStatus: `@${row}?['PL_assignmentStatus']`,
              ToStatus: `@${row}?['PL_assignmentStatus']`,
              Card: 'reassigned',
              ChangedBy: "@triggerBody()?['text_2']",
              Reason: `@concat('to ', ${newEmail})`,
              ...metrics(row, "first(body('Find_actor'))?['Team']"),
            }),
            Add_history: history(),
          }),
        },
      }),
      Respond: respond({
        success: ['boolean', `@${ok}`],
        message: ['string', `@if(${ok}, concat(string(length(body('Group'))), ' claim(s) reassigned'), outputs('Error'))`],
      }),
    }),
  };
}

// ---- TransitionStatus ----
const TRANSITIONS = {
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

function transitionStatus() {
  const c = "outputs('Claim')";
  const card = "triggerBody()?['text_1']";
  const email = "triggerBody()?['text_2']";
  const status = `coalesce(${c}?['PL_assignmentStatus'], '')`;
  const to = "outputs('To')";
  const lvl = level(`${c}?['PL_Sensitive']`);
  const newLevel = `if(equals(${lvl}, 0), 6, 7)`;
  const userOf = (name) => `first(body('${name}'))`;
  const sees = (name) => `greaterOrEquals(${level(`${userOf(name)}?['SensitiveLevel']`)}, ${newLevel})`;
  const rework = `or(equals(${to}, 'RVSRCorrection'), equals(${to}, 'AwardCorrection'))`;
  const stamped = `and(equals(${card}, 'GapComplete'), empty(${c}?['PL_GAPerOfRecord']))`;
  const keep = `and(equals(${card}, 'GapComplete'), ${selfAuthKeep(c, userOf('Find_gaper'))})`;
  const gaper = "outputs('Gaper')";
  const auther = "outputs('Auther')";
  const owner = "outputs('Owner')";
  const historyRow = (toStatus) => compose({
    Title: `@${c}?['Title']`,
    ClaimId: `@${c}?['ClaimId']`,
    FromStatus: `@${status}`,
    ToStatus: `@${toStatus}`,
    Card: `@${card}`,
    ChangedBy: `@${email}`,
    ...metrics(c, "first(body('Find_actor'))?['Team']"),
  });
  const error = `if(empty(${c}), 'assignment not found', if(equals(${card}, 'ExcludeClaim'), if(empty(triggerBody()?['text_3']), 'excludeReason is required', ''), if(equals(${card}, 'MarkSensitive'), if(equals(${lvl}, 7), 'claim is already at sensitivity level 7', ''), if(and(or(equals(${card}, 'Authorize'), equals(${card}, 'ContinueAtAuth')), equals(${status}, 'PendingAuth'), equals(triggerBody()?['boolean'], null)), 'requiresConcurrence is required', if(empty(${to}), concat(${card}, ' is not allowed from ', ${status}), '')))))`;
  const ok = "empty(outputs('Error'))";
  const bucket = "outputs('Bucket')";
  const newStatus = `if(and(${ok}, not(equals(${card}, 'ExcludeClaim')), not(equals(${card}, 'MarkSensitive'))), ${to}, ${status})`;

  const exclude = {
    Exclude_fields: compose({ PL_Excluded: true, PL_ExcludedReason: "@triggerBody()?['text_3']" }),
    Exclude_claim: merge(`${c}?['Id']`, "outputs('Exclude_fields')"),
    Exclude_history: historyRow(status),
    Add_exclude_history: sp('POST', "_api/web/lists/getbytitle('PLEX_StatusHistory')/items", "@string(outputs('Exclude_history'))"),
  };
  const sensitive = {
    Holder: findUser(`${c}?['UserId']`),
    Holder_gaper: findUser(`${c}?['PL_GAPerOfRecord']`),
    Holder_auther: findUser(`${c}?['PL_AuthOfRecord']`),
    Sensitive_fields: compose({
      PL_Sensitive: `@string(${newLevel})`,
      UserId: `@if(${sees('Holder')}, ${c}?['UserId'], null)`,
      AssignedTo: `@if(${sees('Holder')}, ${c}?['AssignedTo'], null)`,
      PL_GAPerOfRecord: `@if(${sees('Holder_gaper')}, ${c}?['PL_GAPerOfRecord'], null)`,
      PL_AuthOfRecord: `@if(${sees('Holder_auther')}, ${c}?['PL_AuthOfRecord'], null)`,
    }),
    Mark_sensitive: merge(`${c}?['Id']`, "outputs('Sensitive_fields')"),
    History: historyRow(status),
    Add_history: history(),
  };
  const move = {
    Gaper: compose(`@if(${stamped}, ${email}, ${c}?['PL_GAPerOfRecord'])`),
    Find_gaper: findUser(gaper),
    Auther: compose(`@if(or(equals(${card}, 'Authorize'), equals(${card}, 'ContinueAtAuth')), ${email}, if(${keep}, ${gaper}, ${c}?['PL_AuthOfRecord']))`),
    Find_auther: findUser(auther),
    // Concurrences wait unassigned until an assistant coach requests one.
    Owner: compose(`@if(equals(${to}, 'PendingConcur'), null, if(equals(${to}, 'PendingAward'), ${orNull(gaper)}, if(equals(${to}, 'AwardCorrection'), if(empty(${gaper}), ${orNull(auther)}, ${gaper}), if(or(equals(${to}, 'PendingAuth'), and(equals(${to}, 'RVSRCorrection'), equals(${status}, 'PendingConcur'))), ${orNull(auther)}, ${c}?['UserId']))))`),
    Find_owner: findUser(owner),
    Fields: compose({
      PL_assignmentStatus: `@${to}`,
      PL_currentStatusTime: '@utcNow()',
      PL_reworkIndicated: `@or(${rework}, equals(${c}?['PL_reworkIndicated'], true))`,
      PL_reworkCount: `@add(int(coalesce(${c}?['PL_reworkCount'], 0)), if(${rework}, 1, 0))`,
      PL_GAPerOfRecord: `@${gaper}`,
      PL_AuthOfRecord: `@${auther}`,
      // A claim only counts as gapped once it leaves PendingAward for PendingAuth.
      PL_GappedByTeam: `@if(and(equals(${card}, 'GapComplete'), empty(${c}?['PL_GappedByTeam'])), ${userOf('Find_gaper')}?['Team'], ${c}?['PL_GappedByTeam'])`,
      // The AUTH team only counts once authorization work is done.
      PL_AuthByTeam: `@if(or(equals(${to}, 'Closed'), equals(${to}, 'ContinuedAtAuth'), equals(${to}, 'PendingConcur')), ${userOf('Find_auther')}?['Team'], ${c}?['PL_AuthByTeam'])`,
      UserId: `@${owner}`,
      AssignedTo: `@if(empty(${owner}), null, coalesce(${userOf('Find_owner')}?['Title'], ${c}?['AssignedTo']))`,
      PL_Bucket: `@${bucketExpr(c, to, 'false')}`,
      PL_LeaseStart: `@if(empty(${owner}), null, utcNow())`,
      PL_Returned: false,
      PL_ContinueRequested: `@equals(${card}, 'ContinueAtAuth')`,
      // A coach's block only covers the stage it was made in.
      PL_ReassignedFrom: null,
    }),
    Update_claim: merge(`${c}?['Id']`, "outputs('Fields')"),
    History: historyRow(to),
    Add_history: history(),
  };
  // A closure or continue is credited to the authorizer, even when someone else concurred.
  const done = `or(equals(${to}, 'Closed'), equals(${to}, 'ContinuedAtAuth'))`;
  Object.assign(move.History.inputs, {
    CreditTo: `@if(${done}, ${auther}, null)`,
    CreditTeam: `@if(${done}, ${userOf('Find_auther')}?['Team'], null)`,
  });
  // Action names must be unique across the whole flow.
  sensitive.Sensitive_history = sensitive.History;
  delete sensitive.History;
  delete sensitive.Add_history;
  sensitive.Add_sensitive_history = sp('POST', "_api/web/lists/getbytitle('PLEX_StatusHistory')/items", "@string(outputs('Sensitive_history'))");

  return {
    triggers: powerApps(
      {
        text: INPUT.text('assignmentId'),
        text_1: INPUT.text('card'),
        text_2: INPUT.text('userEmail'),
        boolean: INPUT.boolean('requiresConcurrence'),
        text_3: INPUT.text('excludeReason'),
      }),
    actions: steps({
      ...configActions(['LeaseMinutes']),
      Get_assignment: itemsWhere('PLEX_ClaimAssignments', "concat('Title eq ''', replace(triggerBody()?['text'], '''', ''''''), '''')", '$top=1'),
      Claim: compose("@first(body('Get_assignment')?['value'])"),
      Get_users: items('PLEX_Users', '$top=5000'),
      Table: compose(TRANSITIONS),
      // A concurred continue ends as ContinuedAtAuth, not Closed.
      To: compose(`@if(and(or(equals(${card}, 'Authorize'), equals(${card}, 'ContinueAtAuth')), equals(${status}, 'PendingAuth'), equals(triggerBody()?['boolean'], true)), 'PendingConcur', if(and(equals(${card}, 'Authorize'), equals(${status}, 'PendingAuth')), 'Closed', if(and(equals(${card}, 'ConcurApproved'), equals(${status}, 'PendingConcur'), equals(${c}?['PL_ContinueRequested'], true)), 'ContinuedAtAuth', coalesce(outputs('Table')?[concat(${status}, '|', ${card})], ''))))`),
      Error: compose(`@${error}`),
      If_allowed: when(ok, {
        Find_actor: findUser(email),
        Switch_card: {
          type: 'Switch',
          expression: `@${card}`,
          cases: {
            Exclude: { case: 'ExcludeClaim', actions: steps(exclude) },
            Sensitive: { case: 'MarkSensitive', actions: steps(sensitive) },
          },
          default: { actions: steps(move) },
        },
        If_actor_known: when("greater(length(body('Find_actor')), 0)", {
          Activity: compose({ LastAction: '@utcNow()' }),
          Record_activity: touchUser("first(body('Find_actor'))"),
        }),
      }),
      Bucket: compose(`@if(empty(${c}), 0, ${bucketExpr(c, newStatus)})`),
      Labels: compose(LABELS),
      Respond: respond({
        success: ['boolean', `@${ok}`],
        message: ['string', `@if(${ok}, 'OK', outputs('Error'))`],
        claimId: ['string', `@coalesce(${c}?['ClaimId'], '')`],
        assignmentId: ['string', "@triggerBody()?['text']"],
        card: ['string', `@${card}`],
        previousStatus: ['string', `@${status}`],
        newStatus: ['string', `@${newStatus}`],
        bucket: ['number', `@${bucket}`],
        bucketLabel: ['string', `@outputs('Labels')?[string(${bucket})]`],
      }),
    }),
  };
}

// ---- EnrichClaim ----
function enrichClaim() {
  const c = "outputs('Claim_row')";
  const a = "outputs('Assignment')";
  const text = (f) => `toLower(coalesce(${c}?['${f}'], ''))`;
  // Padding and stripping punctuation gives whole-word matching without regex.
  const words = (expr) =>
    ['\r', '\n', ',', ';', '.', '/', '-', '(', ')', '|', ':', '[', ']', '"']
      .reduce((s, ch) => `replace(${s}, ${ch === '\r' ? "decodeUriComponent('%0D')" : ch === '\n' ? "decodeUriComponent('%0A')" : `'${ch}'`}, ' ')`, `concat(' ', ${expr}, ' ')`);
  const terms = (name, condition) =>
    where("body('Get_terms')?['value']", `and(equals(item()?['ListName'], '${name}'), ${condition})`);
  const inText = (source) => `contains(${source}, toLower(item()?['Title']))`;
  const hit = (name) => `greater(length(body('${name}')), 0)`;
  const current = `coalesce(${a}?['PL_assignmentStatus'], '')`;
  const lifecycle = `coalesce(${c}?['LifecyclePhase'], '')`;
  const status = "outputs('Status')";
  const flags = "outputs('Flags')";
  const advance = `and(equals(${current}, 'PendingAward'), equals(${status}, 'PendingAuth'))`;
  const gaper = "first(body('Find_gaper'))";
  const auther = "outputs('Auther')";
  const fields = [
    'PL_ALS', 'PL_BWN', 'PL_Homeless', 'PL_Terminal', 'PL_PurpleHeartOriginal', 'PL_AttyFee', 'PL_Backlog',
    'PL_SelfAuth', 'PL_Accrued', 'PL_Sensitive', 'PL_Excluded', 'PL_Bucket', 'DateOfClaim', 'DaysPending',
  ];

  return {
    triggers: {
      When_an_item_is_created_or_modified: {
        ...connector('GetOnUpdatedItems', { dataset: SITE, table: 'PLEX_ClaimAssignments' }),
        recurrence: { frequency: 'Minute', interval: 1 },
        splitOn: "@triggerOutputs()?['body/value']",
        conditions: [{ expression: "@not(equals(triggerOutputs()?['body/PL_Excluded'], true))" }],
      },
    },
    actions: steps({
      Get_assignment: sp('GET', "@concat('_api/web/lists/getbytitle(''PLEX_ClaimAssignments'')/items(', triggerOutputs()?['body/ID'], ')')"),
      Assignment: compose("@body('Get_assignment')"),
      Get_claim: itemsWhere('PLEX_Claims', `concat('Title eq ''', ${a}?['ClaimId'], '''')`, '$top=1'),
      Claim_row: compose("@first(body('Get_claim')?['value'])"),
      If_claim_exists: when(`not(empty(${c}))`, {
        Get_terms: items('PLEX_TermLists', '$top=500'),
        Get_config: items('PLEX_Config', '$top=100'),
        Get_users: items('PLEX_Users', '$top=5000'),
        Backlog_config: where("body('Get_config')?['value']", "equals(item()?['Title'], 'BacklogDays')"),
        Cfg_LeaseMinutes: where("body('Get_config')?['value']", "equals(item()?['Title'], 'LeaseMinutes')"),
        Flash: compose(`@${text('VeteranFlash')}`),
        Issues: compose(`@${text('SpecialIssues')}`),
        Mission: compose(`@${text('SpecialMission')}`),
        Als_words: compose(`@concat(${words("outputs('Flash')")}, ${words("outputs('Issues')")})`),
        Als: terms('als', `contains(outputs('Als_words'), concat(' ', toLower(item()?['Title']), ' '))`),
        Bwn: terms('bwn', `or(${inText("outputs('Flash')")}, ${inText("outputs('Issues')")}, ${inText("outputs('Mission')")})`),
        Homeless: terms('homeless', inText("outputs('Flash')")),
        Terminal: terms('terminal', inText("outputs('Flash')")),
        PurpleHeart: terms('purpleHeart', `or(${inText("outputs('Flash')")}, ${inText("outputs('Issues')")})`),
        AttyFee: terms('attyFee', inText("outputs('Flash')")),
        Flags: compose({
          PL_ALS: `@${hit('Als')}`,
          PL_BWN: `@${hit('Bwn')}`,
          PL_Homeless: `@${hit('Homeless')}`,
          PL_Terminal: `@${hit('Terminal')}`,
          PL_PurpleHeartOriginal: `@and(or(equals(${c}?['EPCode'], '110'), equals(${c}?['EPCode'], '010')), ${hit('PurpleHeart')})`,
          PL_AttyFee: `@or(equals(${text('EPClaimLabel')}, 'attorney fee memo'), ${hit('AttyFee')})`,
          PL_Backlog: `@greater(int(coalesce(${c}?['DaysPending'], 0)), int(coalesce(first(body('Backlog_config'))?['Value'], '125')))`,
          PL_SelfAuth: `@equals(${text('SelfAuthEligible')}, 'yes')`,
          PL_Accrued: `@equals(${c}?['EPCode'], '165')`,
        }),
        // A reworked claim is not advanced by ingestion; it needs the GapComplete card.
        Status: compose(`@if(equals(${current}, ''), if(equals(${lifecycle}, 'Awaiting Award'), 'PendingAward', if(equals(${lifecycle}, 'Awaiting Authorization'), 'PendingAuth', '')), if(and(equals(${current}, 'PendingAward'), equals(${lifecycle}, 'Awaiting Authorization'), not(equals(${a}?['PL_reworkIndicated'], true))), 'PendingAuth', ${current}))`),
        Desired: compose({
          ...Object.fromEntries(fields.slice(0, 9).map((f) => [f, `@${flags}?['${f}']`])),
          PL_Sensitive: `@coalesce(${a}?['PL_Sensitive'], '0')`,
          PL_Excluded: false,
          PL_Bucket: `@${bucketExpr(flags, status, `${a}?['PL_Returned']`)}`,
          DateOfClaim: `@${c}?['DateOfClaim']`,
          DaysPending: `@${c}?['DaysPending']`,
        }),
        Existing: compose(Object.fromEntries(fields.map((f) => [f, `@${a}?['${f}']`]))),
        If_flags_changed: when("not(equals(string(outputs('Desired')), string(outputs('Existing'))))", {
          Update_flags: merge(`${a}?['Id']`, "outputs('Desired')"),
        }),
        If_status_changed: when(`not(equals(${status}, ${current}))`, {
          Find_gaper: findUser(`${a}?['PL_GAPerOfRecord']`),
          Merged: compose(`@union(${a}, outputs('Desired'))`),
          Auther: compose(`@if(and(${advance}, ${selfAuthKeep("outputs('Merged')", gaper)}), ${a}?['PL_GAPerOfRecord'], ${a}?['PL_AuthOfRecord'])`),
          Status_fields: compose({
            PL_assignmentStatus: `@${status}`,
            PL_currentStatusTime: '@utcNow()',
            PL_AuthOfRecord: `@${auther}`,
            PL_GappedByTeam: `@if(and(${advance}, empty(${a}?['PL_GappedByTeam'])), ${gaper}?['Team'], ${a}?['PL_GappedByTeam'])`,
            // Names held from the export that are not PLEX users stay held.
            UserId: `@if(and(${advance}, not(startsWith(coalesce(${a}?['UserId'], ''), 'export:'))), ${orNull(auther)}, ${a}?['UserId'])`,
            AssignedTo: `@if(and(${advance}, empty(${auther}), not(startsWith(coalesce(${a}?['UserId'], ''), 'export:'))), null, ${a}?['AssignedTo'])`,
          }),
          Update_status: merge(`${a}?['Id']`, "outputs('Status_fields')"),
          History: compose({
            Title: `@${a}?['Title']`,
            ClaimId: `@${a}?['ClaimId']`,
            FromStatus: `@${current}`,
            ToStatus: `@${status}`,
            Card: 'ingestion',
            ChangedBy: 'PLEX - Enrich Claim',
            ...metrics(a, `${gaper}?['Team']`),
          }),
          Add_history: history(),
        }),
      }),
    }),
  };
}

// ---- ImportWorkQueue ----
const CLAIM_COLUMNS = {
  DateOfClaim: ['Date of Claim', 'date'],
  ClaimLevelStatus: ['Claim Level Status'],
  Contentions: ['Contentions', 'number'],
  DaysPending: ['Days Pending', 'number'],
  EPCode: ['EP Code'],
  EPClaimLabel: ['EP Claim Label'],
  LifecyclePhase: ['Lifecycle Phase'],
  WorkType: ['Work Type'],
  SpecialMission: ['Special Mission'],
  SpecialIssues: ['Special Issues'],
  VeteranFlash: ['Veteran Flash'],
  RegionalOffice: ['Regional Office'],
  VeteranName: ['Veteran Name'],
  TerminalDigit: ['Terminal Digit'],
  PowerOfAttorney: ['Power of Attorney'],
  SelfAuthEligible: ['Self Auth Eligible'],
};
const QUEUE_COLUMNS = {
  Team: ['Team'],
  WorkflowPosition: ['Workflow Position'],
  DaysAssignedToRO: ['Days Assigned to RO', 'number'],
  // Groups a veteran's claims. Sensitive: never copy it into history or exports.
  VeteranKey: ['File Number'],
};
const ASSIGNEE_COLUMN = { Assignee: ['Assigned To'] };
const QUEUE_FIELDS = [...Object.keys(QUEUE_COLUMNS), 'DateOfClaim', 'DaysPending'];
const REQUIRED_COLUMNS = ['Claim ID', 'Date of Claim', 'Days Pending', 'Lifecycle Phase', 'Days Assigned to RO', 'Assigned To', 'Team'];

function importWorkQueue() {
  const CR = "decodeUriComponent('%0D')";
  const LF = "decodeUriComponent('%0A')";
  const TAB = "decodeUriComponent('%09')";
  const ROW = "decodeUriComponent('%1E')";
  const itemId = "triggerOutputs()?['body/ID']";
  const list = (table, extra) => ({ ...connector('GetItems', { dataset: SITE, table, ...extra }), runtimeConfiguration: { paginationPolicy: { minimumItemCount: 100000 } } });
  const setImport = (status, result) =>
    sp('POST', `@concat('_api/web/lists/getbytitle(''PLEX_Imports'')/items(', ${itemId}, ')')`,
      `@string(json(concat('{"ImportStatus":"${status}","Result":"', ${result}, '"}')))`, true);
  const create = (name, bodyExpr) => sp('POST', `_api/web/lists/getbytitle('${name}')/items`, `@string(${bodyExpr})`);
  const update = (name, idExpr, bodyExpr) =>
    sp('POST', `@concat('_api/web/lists/getbytitle(''${name}'')/items(', ${idExpr}, ')')`, `@string(${bodyExpr})`, true);
  const select = (from, map) => ({ type: 'Select', inputs: { from: `@${from}`, select: map } });

  const columns = { ...CLAIM_COLUMNS, ...QUEUE_COLUMNS, ...ASSIGNEE_COLUMN };
  const names = ['Claim ID', ...Object.values(columns).map(([n]) => n)];
  // Position of a column: the number of separators before it in the header line. -1 when absent.
  const position = (name) =>
    `if(contains(outputs('Header'), concat(${TAB}, '${name}', ${TAB})), sub(length(split(first(split(outputs('Header'), concat(${TAB}, '${name}', ${TAB}))), ${TAB})), 1), -1)`;
  // Absent optional columns point at the empty cell appended to every row.
  const cell = (name) => `trim(split(concat(item(), ${TAB}), ${TAB})[if(equals(outputs('Positions')?['${name}'], -1), length(split(item(), ${TAB})), outputs('Positions')?['${name}'])])`;
  const value = ([name, type]) => {
    const v = cell(name);
    if (type === 'number') return `@if(empty(${v}), null, int(if(empty(${v}), '0', ${v})))`;
    if (type === 'date') {
      const part = (n) => `split(concat(${v}, '//'), '/')[${n}]`;
      // Noon UTC keeps the same calendar date in every US time zone.
      return `@if(empty(${v}), null, concat(${part(2)}, '-', ${part(0)}, '-', ${part(1)}, 'T12:00:00Z'))`;
    }
    return `@if(empty(${v}), null, ${v})`;
  };

  const row = "items('Each_claim')";
  const old = "outputs('Old')";
  const asg = "outputs('Asg')";
  const signature = (source, fields) =>
    `concat(${fields.map((f) => {
      if (f === 'DateOfClaim') return `first(split(coalesce(${source}?['${f}'], ''), 'T'))`;
      // Existing list numbers can come back as decimals, so normalise before comparing.
      if (CLAIM_COLUMNS[f]?.[1] === 'number' || QUEUE_COLUMNS[f]?.[1] === 'number') return `formatNumber(coalesce(${source}?['${f}'], -1), '0')`;
      return `trim(replace(coalesce(${source}?['${f}'], ''), ${CR}, ''))`;
    }).join(", '|', ")})`;
  const workable = (x) => `or(equals(${x}?['LifecyclePhase'], 'Awaiting Award'), equals(${x}?['LifecyclePhase'], 'Awaiting Authorization'))`;
  const listed = (keys, id) => `contains(outputs('${keys}'), concat(${TAB}, ${id}, ${TAB}))`;
  const keyList = (name) => compose(`@concat(${TAB}, join(body('${name}'), ${TAB}), ${TAB})`);

  const phaseChanged = `and(not(empty(${old})), not(equals(coalesce(${old}?['LifecyclePhase'], ''), coalesce(${row}?['LifecyclePhase'], ''))))`;
  const status = `coalesce(${asg}?['PL_assignmentStatus']?['Value'], '')`;
  // Finished claims start over on any phase change; RVSR corrections only once back at Awaiting Award.
  const reentry = `and(${phaseChanged}, or(equals(${status}, 'Closed'), equals(${status}, 'ContinuedAtAuth'), and(equals(${status}, 'RVSRCorrection'), equals(${row}?['LifecyclePhase'], 'Awaiting Award'))))`;
  const included = `not(equals(${asg}?['PL_Excluded'], true))`;
  const claimChanged = `or(empty(${old}), not(equals(${signature(old, Object.keys(CLAIM_COLUMNS))}, ${signature(row, Object.keys(CLAIM_COLUMNS))})))`;
  const queueChanged = `not(equals(${signature(asg, QUEUE_FIELDS)}, ${signature(row, QUEUE_FIELDS)}))`;
  const fieldsOf = (keys) => Object.fromEntries(keys.map((f) => [f, `@${row}?['${f}']`]));

  // Who holds the claim according to the export. "jeffery *herring" reads as "jeffery herring".
  const name = "outputs('Name')";
  const team = `coalesce(${row}?['Team'], '')`;
  const queueHolder = `contains(concat(',', toLower(replace(${cfg('QueueHolders', 'jeffery herring,kerry chamberlain')}, ', ', ',')), ','), concat(',', ${name}, ','))`;
  const free = `or(and(equals(${team}, ${cfg('QueueTeam', 'A&A Distribution')}), or(empty(${name}), ${queueHolder})), and(startsWith(${team}, 'RVSR'), empty(${name})))`;
  const marker = "outputs('Marker')";
  const person = `and(not(equals(${marker}, 'queue')), not(equals(${marker}, 'none')))`;
  const previous = `coalesce(${asg}?['PL_ImportAssignee'], '')`;
  const matched = "greater(length(body('Match_user')), 0)";
  const match = "first(body('Match_user'))";
  const holderId = `coalesce(${match}?['UserEmail'], concat('export:', ${name}))`;
  // Only a change in the export moves a claim, so repeat imports keep PLEX picks, releases and leases.
  const holderChanged = `or(empty(${asg}), ${reentry}, not(equals(${marker}, ${previous})), and(startsWith(coalesce(${asg}?['UserId'], ''), 'export:'), ${matched}))`;
  const open = `or(empty(${asg}), ${reentry}, and(not(equals(${status}, 'Closed')), not(equals(${status}, 'ContinuedAtAuth')), not(equals(${status}, 'PendingConcur'))))`;
  const ofRecord = (phase) => `and(${matched}, equals(${row}?['LifecyclePhase'], '${phase}'))`;
  const holder = {
    Name: compose(`@toLower(trim(replace(coalesce(${row}?['Assignee'], ''), '*', '')))`),
    Marker: compose(`@if(${free}, 'queue', if(empty(${name}), 'none', ${name}))`),
    Match_user: where("body('Get_users')?['value']", `and(${person}, not(empty(item()?['UserEmail'])), or(equals(toLower(coalesce(item()?['ExportName'], '')), ${name}), equals(first(split(toLower(coalesce(item()?['UserEmail'], '')), '@')), replace(${name}, ' ', '.'))))`),
    Held: compose({
      UserId: `@if(${person}, ${holderId}, null)`,
      AssignedTo: `@if(${person}, coalesce(${match}?['Title'], ${name}), null)`,
      PL_LeaseStart: `@if(${person}, utcNow(), null)`,
      PL_GAPAssigned: `@if(${ofRecord('Awaiting Award')}, ${holderId}, null)`,
      PL_GAPerOfRecord: `@if(${ofRecord('Awaiting Award')}, ${holderId}, ${asg}?['PL_GAPerOfRecord'])`,
      PL_AUTHAssigned: `@if(${ofRecord('Awaiting Authorization')}, ${holderId}, null)`,
      PL_AuthOfRecord: `@if(${ofRecord('Awaiting Authorization')}, ${holderId}, ${asg}?['PL_AuthOfRecord'])`,
      PL_Returned: false,
    }),
    // A claim is released only when the export moves it from a person back to the queue.
    Released: compose(`@if(and(not(empty(${previous})), not(equals(${previous}, 'queue')), not(equals(${previous}, 'none'))), json('{"UserId":null,"AssignedTo":null,"PL_LeaseStart":null,"PL_GAPAssigned":null,"PL_AUTHAssigned":null}'), json('{}'))`),
    Holder_fields: compose(`@if(and(${holderChanged}, ${open}), union(if(${person}, outputs('Held'), if(equals(${marker}, 'none'), json('{"PL_Returned":true}'), outputs('Released'))), json(concat('{"PL_ImportAssignee":"', replace(${marker}, '"', ''), '"}'))), json('{}'))`),
  };

  const perClaim = {
    Find_claim: where("body('Get_claims')?['value']", `equals(item()?['Title'], ${row}?['Title'])`),
    Find_assignment: where("body('Get_assignments')?['value']", `equals(item()?['ClaimId'], ${row}?['Title'])`),
    Old: compose("@first(body('Find_claim'))"),
    Asg: compose("@first(body('Find_assignment'))"),
    Claim_fields: compose(fieldsOf(['Title', ...Object.keys(CLAIM_COLUMNS)])),
    Queue_fields: compose(fieldsOf(QUEUE_FIELDS)),
    ...holder,
    // Claims are written first so Enrich reads current data when the assignment change triggers it.
    If_new_claim: when(`and(${included}, empty(${old}))`, {
      Add_claim: create('PLEX_Claims', "outputs('Claim_fields')"),
    }),
    If_changed_claim: when(`and(${included}, not(empty(${old})), ${claimChanged})`, {
      Update_claim: update('PLEX_Claims', `${old}?['ID']`, "outputs('Claim_fields')"),
    }),
    If_new_assignment: when(`and(empty(${asg}), ${workable(row)})`, {
      New_assignment: compose(`@union(outputs('Queue_fields'), outputs('Holder_fields'), json(concat('{"Title":"A-', ${row}?['Title'], '","ClaimId":"', ${row}?['Title'], '"}')))`),
      Add_assignment: create('PLEX_ClaimAssignments', "outputs('New_assignment')"),
    }),
    If_changed_assignment: when(`and(not(empty(${asg})), ${included}, or(${claimChanged}, ${queueChanged}, and(${holderChanged}, ${open})))`, {
      Reset: compose({
        PL_assignmentStatus: null, PL_currentStatusTime: null, PL_reworkIndicated: null, PL_reworkCount: null,
        PL_Excluded: false, PL_ExcludedReason: null, PL_GAPAssigned: null, PL_AUTHAssigned: null,
        PL_GAPerOfRecord: null, PL_GappedByTeam: null, PL_AuthOfRecord: null, PL_AuthByTeam: null,
        PL_Bucket: null, UserId: null, AssignedTo: null, PL_LeaseStart: null, PL_Returned: false, PL_ReassignedFrom: null,
      }),
      Assignment_fields: compose(`@union(outputs('Queue_fields'), if(${reentry}, outputs('Reset'), json('{}')), outputs('Holder_fields'))`),
      Update_assignment: update('PLEX_ClaimAssignments', `${asg}?['ID']`, "outputs('Assignment_fields')"),
      If_reentry: when(reentry, {
        History: compose({
          Title: `@${asg}?['Title']`,
          ClaimId: `@${row}?['Title']`,
          FromStatus: `@${status}`,
          ToStatus: '',
          Card: 'reentry',
          ChangedBy: 'PLEX - Import Work Queue',
        }),
        Add_history: history(),
      }),
    }),
  };

  const work = {
    Get_attachments: sp('GET', `@concat('_api/web/lists/getbytitle(''PLEX_Imports'')/items(', ${itemId}, ')/AttachmentFiles')`),
    Csv_files: where("body('Get_attachments')?['value']", "endsWith(toLower(item()?['FileName']), '.csv')"),
    If_no_csv: when("equals(length(body('Csv_files')), 0)", {
      Set_no_csv: setImport('Failed', `'No .csv file was found on import item ', string(${itemId}), '.'`),
      Stop_no_csv: { type: 'Terminate', inputs: { runStatus: 'Cancelled' } },
    }),
    Get_content: sp('GET', "@concat('_api/web/GetFileByServerRelativePath(decodedurl=@p)/$value?@p=''', encodeUriComponent(replace(first(body('Csv_files'))?['ServerRelativeUrl'], '''', '''''')), '''')"),
    // ="..." is the export's Excel-safe wrapper.
    Text: compose(`@replace(replace(replace(string(body('Get_content')), decodeUriComponent('%EF%BB%BF'), ''), ${CR}, ''), '="', '"')`),
    // Splitting on quotes leaves unquoted text in the even segments, so only those commas and line breaks separate.
    Parts: compose("@split(outputs('Text'), '\"')"),
    Segments: select("range(0, length(outputs('Parts')))",
      `@if(equals(mod(item(), 2), 0), replace(replace(outputs('Parts')[item()], ',', ${TAB}), ${LF}, ${ROW}), replace(replace(outputs('Parts')[item()], ${LF}, ' '), ${TAB}, ' '))`),
    Lines: compose(`@split(join(body('Segments'), ''), ${ROW})`),
    Header: compose(`@concat(${TAB}, first(outputs('Lines')), ${TAB})`),
    Positions: compose(Object.fromEntries(names.map((n) => [n, `@${position(n)}`]))),
    Missing_columns: where(`json('${JSON.stringify(REQUIRED_COLUMNS)}')`, "equals(outputs('Positions')?[item()], -1)"),
    If_missing_columns: when("greater(length(body('Missing_columns')), 0)", {
      Set_missing: setImport('Failed', "'The file is missing columns: ', join(body('Missing_columns'), ', ')"),
      Stop: { type: 'Terminate', inputs: { runStatus: 'Cancelled' } },
    }),
    Data_lines: where("skip(outputs('Lines'), 1)",
      `and(equals(length(split(item(), ${TAB})), length(split(first(outputs('Lines')), ${TAB}))), not(empty(${cell('Claim ID')})))`),
    Rows: select("body('Data_lines')", {
      Title: `@${cell('Claim ID')}`,
      ...Object.fromEntries(Object.entries(columns).map(([f, column]) => [f, value(column)])),
    }),
    ...configActions(['QueueTeam', 'QueueHolders']),
    Get_claims: list('PLEX_Claims'),
    Get_assignments: list('PLEX_ClaimAssignments'),
    Claim_titles: select("body('Get_claims')?['value']", "@item()?['Title']"),
    Claim_keys: keyList('Claim_titles'),
    Queued_ids: select("body('Get_assignments')?['value']", "@item()?['ClaimId']"),
    Queued_keys: keyList('Queued_ids'),
    New_claims: where("body('Rows')", `not(${listed('Claim_keys', "item()?['Title']")})`),
    New_queue: where("body('Rows')", `and(${workable('item()')}, not(${listed('Queued_keys', "item()?['Title']")}))`),
    Each_claim: {
      type: 'Foreach',
      foreach: "@body('Rows')",
      actions: steps(perClaim),
      runtimeConfiguration: { concurrency: { repetitions: 10 } },
    },
    Set_done: setImport('Done', "string(length(body('Rows'))), ' claims in file. New: ', string(length(body('New_claims'))), '. Added to queue: ', string(length(body('New_queue'))), '.'"),
  };

  const actions = steps({
    Get_users: items('PLEX_Users', '$top=5000'),
    Find_importer: findUser("triggerOutputs()?['body/Author/Email']"),
    If_not_allowed: when("not(equals(first(body('Find_importer'))?['CanImport'], true))", {
      Set_rejected: setImport('Rejected', "'You do not have import permission (CanImport in PLEX_Users).'"),
      Reject: { type: 'Terminate', inputs: { runStatus: 'Cancelled' } },
    }),
    Set_running: setImport('Running', "''"),
    Import: { type: 'Scope', actions: steps(work) },
    Set_failed: setImport('Failed', "'Import stopped part way. Check the flow run history, then import the file again.'"),
  });
  actions.Set_failed.runAfter = { Import: ['Failed', 'TimedOut'] };

  return {
    triggers: {
      When_an_item_is_created_or_modified: {
        ...connector('GetOnUpdatedItems', { dataset: SITE, table: 'PLEX_Imports' }),
        recurrence: { frequency: 'Minute', interval: 1 },
        splitOn: "@triggerOutputs()?['body/value']",
        conditions: [{ expression: "@equals(triggerOutputs()?['body/ImportStatus'], 'Ready')" }],
      },
    },
    actions,
  };
}

// ---- ReleaseStaleClaims ----
// Lease: a held claim not actioned within LeaseMinutes is released.
// Heartbeat: from HeartbeatStart, a person idle for HeartbeatMinutes loses held claims.
// Award returns are exempt, as is RVSR correction, which waits on someone else.
function releaseStaleClaims() {
  const minutes = (key, fallback) => `mul(int(${cfg(key, fallback)}), 600000000)`;
  const age = (value) => `sub(ticks(utcNow()), ticks(${value}))`;
  const clock = (value) => `add(mul(int(first(split(${value}, ':'))), 60), int(last(split(${value}, ':'))))`;
  const local = `convertFromUtc(utcNow(), ${cfg('StationTimeZone', 'Eastern Standard Time')}, 'HH:mm')`;
  // and() evaluates every argument, so null values need defaults even behind an empty() check.
  const started = "coalesce(item()?['PL_LeaseStart'], utcNow())";
  const lease = `greaterOrEquals(${age(started)}, ${minutes('LeaseMinutes', 60)})`;
  const heartbeat = `and(greaterOrEquals(sub(${clock(local)}, ${clock(cfg('HeartbeatStart', '14:30'))}), int(${cfg('HeartbeatMinutes', 30)})), greaterOrEquals(${age(started)}, ${minutes('HeartbeatMinutes', 30)}), not(contains(outputs('Active_keys'), concat('|', toLower(coalesce(item()?['UserId'], '')), '|'))))`;
  const stale = `and(not(empty(item()?['UserId'])), not(startsWith(coalesce(item()?['UserId'], ''), 'export:')), not(equals(item()?['PL_Returned'], true)), not(equals(item()?['PL_Excluded'], true)), not(empty(item()?['PL_LeaseStart'])), or(${lease}, ${heartbeat}))`;
  const c = "items('Each_stale')";
  const gap = `equals(${c}?['PL_assignmentStatus'], 'PendingAward')`;

  return {
    triggers: { Every_5_minutes: { type: 'Recurrence', recurrence: { frequency: 'Minute', interval: 5 } } },
    actions: steps({
      ...configActions(['LeaseMinutes', 'HeartbeatStart', 'HeartbeatMinutes', 'StationTimeZone']),
      Get_users: items('PLEX_Users', '$top=5000'),
      Active_users: where("body('Get_users')?['value']", `and(not(empty(item()?['LastAction'])), not(empty(item()?['UserEmail'])), less(${age("coalesce(item()?['LastAction'], '2000-01-01T00:00:00Z')")}, ${minutes('HeartbeatMinutes', 30)}))`),
      Active_emails: { type: 'Select', inputs: { from: "@body('Active_users')", select: "@toLower(item()?['UserEmail'])" } },
      Active_keys: compose("@concat('|', join(body('Active_emails'), '|'), '|')"),
      Get_held: itemsWhere('PLEX_ClaimAssignments', "'PL_assignmentStatus eq ''PendingAward'' or PL_assignmentStatus eq ''PendingAuth'' or PL_assignmentStatus eq ''PendingConcur'''", '$top=5000'),
      Stale: where("body('Get_held')?['value']", stale),
      Each_stale: {
        type: 'Foreach',
        foreach: "@body('Stale')",
        actions: steps({
          Release_fields: compose({
            UserId: null,
            AssignedTo: null,
            PL_LeaseStart: null,
            PL_GAPAssigned: null,
            PL_AUTHAssigned: null,
            PL_GAPerOfRecord: `@if(${gap}, null, ${c}?['PL_GAPerOfRecord'])`,
            PL_AuthOfRecord: `@if(equals(${c}?['PL_assignmentStatus'], 'PendingAuth'), null, ${c}?['PL_AuthOfRecord'])`,
          }),
          Release: merge(`${c}?['Id']`, "outputs('Release_fields')"),
          Holder: findUser(`${c}?['UserId']`),
          History: compose({
            Title: `@${c}?['Title']`,
            ClaimId: `@${c}?['ClaimId']`,
            FromStatus: `@${c}?['PL_assignmentStatus']`,
            ToStatus: `@${c}?['PL_assignmentStatus']`,
            Card: 'released',
            ChangedBy: 'PLEX - Release Stale Claims',
            Reason: `@if(greaterOrEquals(${minutesSince(`${c}?['PL_LeaseStart']`)}, int(${cfg('LeaseMinutes', 60)})), 'lease expired', 'idle')`,
            ...metrics(c, "first(body('Holder'))?['Team']"),
          }),
          Add_history: history(),
        }),
      },
    }),
  };
}

// ---- ArchiveHistory ----
// Past HistoryMaxRows, the oldest rows move to a CSV file, leaving about half in the list.
function archiveHistory() {
  const columns = ['Id', 'ClaimId', 'Title', 'FromStatus', 'ToStatus', 'Card', 'ChangedBy', 'ActionTime',
    'Holder', 'ActorTeam', 'Bucket', 'MinutesInStatus', 'MinutesHeld', 'LeaseMinutesLeft', 'ReworkCount', 'DaysPending', 'SelfAuth', 'Reason', 'CreditTo', 'CreditTeam'];
  const cell = (column) => `replace(string(coalesce(item()?['${column}'], ${column === 'ActionTime' ? "item()?['Created'], " : ''}'')), '"', '""')`;
  const line = `concat('"', ${columns.map(cell).join(`, '","', `)}, '"')`;
  const max = "outputs('Max_rows')";
  const count = "length(body('Get_history')?['value'])";

  return {
    // Overnight, so the dashboard never loses rows from the current day.
    triggers: { Daily: { type: 'Recurrence', recurrence: { frequency: 'Day', interval: 1, timeZone: 'Eastern Standard Time', schedule: { hours: ['1'], minutes: [0] } } } },
    actions: steps({
      ...configActions(['HistoryMaxRows']),
      // One read returns at most 5000 rows, so a higher limit would never be exceeded.
      Max_rows: compose(`@min(int(${cfg('HistoryMaxRows', 4000)}), 4999)`),
      Get_history: items('PLEX_StatusHistory', '$orderby=Id asc&$top=5000'),
      // The batch is capped to stay within daily request limits.
      Batch: compose(`@take(body('Get_history')?['value'], if(greater(${count}, ${max}), min(2000, sub(${count}, div(${max}, 2))), 0))`),
      If_over: when("greater(length(outputs('Batch')), 0)", {
        Lines: { type: 'Select', inputs: { from: "@outputs('Batch')", select: `@${line}` } },
        Save_file: sp('POST', "@concat('_api/web/GetFolderByServerRelativeUrl(''/sites/PLEX/PLEX_Archive'')/Files/add(url=''StatusHistory_', formatDateTime(utcNow(), 'yyyyMMdd_HHmmss'), '.csv'',overwrite=false)')",
          `@concat('${columns.join(',')}', decodeUriComponent('%0D%0A'), join(body('Lines'), decodeUriComponent('%0D%0A')))`),
        // Runs only after the file is saved.
        Each_archived: {
          type: 'Foreach',
          foreach: "@outputs('Batch')",
          actions: steps({
            Delete_row: sp('DELETE', "@concat('_api/web/lists/getbytitle(''PLEX_StatusHistory'')/items(', items('Each_archived')?['Id'], ')')"),
          }),
        },
      }),
    }),
  };
}

// ---- DashboardStats ----
// Today's counts, summarised into one row so the app never counts large lists itself.
function dashboardStats() {
  const zone = cfg('StationTimeZone', 'Eastern Standard Time');
  const dayStart = `convertToUtc(formatDateTime(convertFromUtc(utcNow(), ${zone}, 'yyyy-MM-ddTHH:mm:ss'), 'yyyy-MM-ddT00:00:00'), ${zone})`;
  const kind = "if(equals(item()?['ToStatus'], 'Closed'), 'C', if(equals(item()?['ToStatus'], 'ContinuedAtAuth'), 'N', if(and(equals(item()?['ToStatus'], 'PendingAuth'), or(equals(item()?['Card'], 'GapComplete'), and(equals(item()?['Card'], 'ingestion'), equals(item()?['FromStatus'], 'PendingAward'), not(empty(item()?['ActorTeam']))))), 'G', 'x')))";
  const team = "coalesce(item()?['CreditTeam'], item()?['ActorTeam'], '')";
  const person = "toLower(coalesce(item()?['CreditTo'], if(equals(item()?['Card'], 'ingestion'), item()?['Holder'], item()?['ChangedBy']), ''))";
  const keys = (value) => ({ type: 'Select', inputs: { from: "@body('Get_today')?['value']", select: `@concat('<', ${kind}, '|', ${value}, '>')` } });
  const count = (joined, k, value) => `@sub(length(split(outputs('${joined}'), concat('<${k}|', ${value}, '>'))), 1)`;
  const total = (k) => `@sub(length(split(outputs('Team_joined'), '<${k}|')), 1)`;
  const open = (name, condition) => ({ [name]: where("body('Get_open')?['value']", `and(not(equals(item()?['PL_Excluded'], true)), ${condition})`) });
  const status = (s) => `equals(item()?['PL_assignmentStatus'], '${s}')`;
  const email = "toLower(coalesce(item()?['UserEmail'], ''))";
  // G gap, C closed, N continued, R RVSR return, A award return, E exclusion, L lease return, P pick, M reassigned.
  const card = "coalesce(item()?['Card'], '')";
  const is = (value) => `equals(${card}, '${value}')`;
  const eventKind = `if(not(equals(${kind}, 'x')), ${kind}, if(${is('ReturnToRVSR')}, 'R', if(${is('ReturnForAwardCorrection')}, 'A', if(${is('ExcludeClaim')}, 'E', if(${is('released')}, 'L', if(startsWith(${card}, 'picked'), 'P', if(${is('reassigned')}, 'M', 'x')))))))`;
  const eventPerson = `if(${is('released')}, toLower(coalesce(item()?['Holder'], '')), ${person})`;

  return {
    triggers: { Every_5_minutes: { type: 'Recurrence', recurrence: { frequency: 'Minute', interval: 5 } } },
    actions: steps({
      ...configActions(['StationTimeZone']),
      Day_start: compose(`@${dayStart}`),
      Get_today: itemsWhere('PLEX_StatusHistory', `concat('ActionTime ge datetime''', formatDateTime(outputs('Day_start'), 'yyyy-MM-ddTHH:mm:ssZ'), '''')`, '$top=5000'),
      Get_users: items('PLEX_Users', '$top=5000'),
      Get_open: itemsWhere('PLEX_ClaimAssignments', "'UserId eq null and PL_Bucket ne null'", '$top=5000'),
      Team_keys: keys(team),
      Team_joined: compose("@join(body('Team_keys'), '')"),
      Person_keys: keys(person),
      Person_joined: compose("@join(body('Person_keys'), '')"),
      With_team: where("body('Get_users')?['value']", "not(empty(item()?['Team']))"),
      Team_names: { type: 'Select', inputs: { from: "@body('With_team')", select: "@item()?['Team']" } },
      // Teams come from PLEX_Users, so new teams appear without any change here.
      Teams: { type: 'Select', inputs: { from: "@union(body('Team_names'), body('Team_names'))", select: { t: '@item()', g: count('Team_joined', 'G', 'item()'), c: count('Team_joined', 'C', 'item()'), n: count('Team_joined', 'N', 'item()') } } },
      With_email: where("body('Get_users')?['value']", "not(empty(item()?['UserEmail']))"),
      People: { type: 'Select', inputs: { from: "@body('With_email')", select: { e: `@${email}`, g: count('Person_joined', 'G', email), c: count('Person_joined', 'C', email) } } },
      ...open('Open_award', status('PendingAward')),
      ...open('Open_selfauth', `${status('PendingAward')}, equals(item()?['PL_SelfAuth'], true)`),
      ...open('Open_auth', status('PendingAuth')),
      ...open('Open_concur', status('PendingConcur')),
      Stats: compose({
        day: `@formatDateTime(convertFromUtc(utcNow(), ${zone}, 'yyyy-MM-ddTHH:mm:ss'), 'yyyy-MM-dd')`,
        asOf: '@utcNow()',
        totals: { g: total('G'), c: total('C'), n: total('N') },
        available: {
          award: "@length(body('Open_award'))",
          selfauth: "@length(body('Open_selfauth'))",
          auth: "@length(body('Open_auth'))",
          concur: "@length(body('Open_concur'))",
        },
        teams: "@body('Teams')",
        users: "@body('People')",
      }),
      // One row per day keeps report data after the history list is trimmed.
      // Each event is kind|person|team|minutes held|days pending, with no claim or veteran details.
      Events: { type: 'Select', inputs: { from: "@body('Get_today')?['value']", select: `@concat(${eventKind}, '|', ${eventPerson}, '|', ${team}, '|', string(coalesce(item()?['MinutesHeld'], '')), '|', string(coalesce(item()?['DaysPending'], '')))` } },
      Report_events: where("body('Events')", "not(startsWith(item(), 'x|'))"),
      Get_inventory: itemsWhere('PLEX_ClaimAssignments', "'PL_assignmentStatus eq ''PendingAward'' or PL_assignmentStatus eq ''PendingAuth'' or PL_assignmentStatus eq ''AwardCorrection'' or PL_assignmentStatus eq ''RVSRCorrection'' or PL_assignmentStatus eq ''PendingConcur'''", '$top=5000'),
      Counted: where("body('Get_inventory')?['value']", "not(equals(item()?['PL_Excluded'], true))"),
      // bucket|days pending|backlog|held
      Inventory: { type: 'Select', inputs: { from: "@body('Counted')", select: "@concat(string(coalesce(item()?['PL_Bucket'], 6)), '|', string(coalesce(item()?['DaysPending'], 0)), '|', if(equals(item()?['PL_Backlog'], true), '1', '0'), '|', if(empty(item()?['UserId']), '0', '1'))" } },
      Day_key: compose(`@int(formatDateTime(convertFromUtc(utcNow(), ${zone}, 'yyyy-MM-ddTHH:mm:ss'), 'yyyyMMdd'))`),
      Day_row: compose({
        Title: "@concat('d-', string(outputs('Day_key')))",
        DayKey: "@outputs('Day_key')",
        StatsJson: "@join(body('Report_events'), '~')",
        Inventory: "@join(body('Inventory'), '~')",
      }),
      Get_day: itemsWhere('PLEX_Stats', "concat('DayKey eq ', string(outputs('Day_key')))", '$top=1'),
      If_new_day: when("equals(length(body('Get_day')?['value']), 0)", {
        Add_day: sp('POST', "_api/web/lists/getbytitle('PLEX_Stats')/items", "@string(outputs('Day_row'))"),
      }),
      If_day_exists: when("greater(length(body('Get_day')?['value']), 0)", {
        Save_day: sp('POST', "@concat('_api/web/lists/getbytitle(''PLEX_Stats'')/items(', first(body('Get_day')?['value'])?['Id'], ')')", "@string(outputs('Day_row'))", true),
      }),
      Row: compose({ Title: 'today', StatsJson: "@string(outputs('Stats'))" }),
      Get_stats: itemsWhere('PLEX_Stats', "'Title eq ''today'''", '$top=1'),
      If_new: when("equals(length(body('Get_stats')?['value']), 0)", {
        Add_stats: sp('POST', "_api/web/lists/getbytitle('PLEX_Stats')/items", "@string(outputs('Row'))"),
      }),
      If_exists: when("greater(length(body('Get_stats')?['value']), 0)", {
        Save_stats: sp('POST', "@concat('_api/web/lists/getbytitle(''PLEX_Stats'')/items(', first(body('Get_stats')?['value'])?['Id'], ')')", "@string(outputs('Row'))", true),
      }),
    }),
  };
}

export const FLOWS = [
  { id: '7a1c4e10-0b6d-4c8e-9f1a-2d3b5c7e9a08', name: 'PLEX - Reassign Claim', file: 'PLEXReassignClaim', body: reassignClaim() },
  { id: '7a1c4e10-0b6d-4c8e-9f1a-2d3b5c7e9a07', name: 'PLEX - Dashboard Stats', file: 'PLEXDashboardStats', body: dashboardStats() },
  { id: '7a1c4e10-0b6d-4c8e-9f1a-2d3b5c7e9a06', name: 'PLEX - Archive History', file: 'PLEXArchiveHistory', body: archiveHistory() },
  { id: '7a1c4e10-0b6d-4c8e-9f1a-2d3b5c7e9a05', name: 'PLEX - Release Stale Claims', file: 'PLEXReleaseStaleClaims', body: releaseStaleClaims() },
  { id: '7a1c4e10-0b6d-4c8e-9f1a-2d3b5c7e9a04', name: 'PLEX - Import Work Queue', file: 'PLEXImportWorkQueue', body: importWorkQueue() },
  { id: '7a1c4e10-0b6d-4c8e-9f1a-2d3b5c7e9a01', name: 'PLEX - Enrich Claim', file: 'PLEXEnrichClaim', body: enrichClaim() },
  { id: '7a1c4e10-0b6d-4c8e-9f1a-2d3b5c7e9a02', name: 'PLEX - Pick Next Claim', file: 'PLEXPickNextClaim', body: pickNextClaim() },
  { id: '7a1c4e10-0b6d-4c8e-9f1a-2d3b5c7e9a03', name: 'PLEX - Transition Status', file: 'PLEXTransitionStatus', body: transitionStatus() },
];

function flowJson({ body }) {
  // Request triggers can't use concurrency control together with a Response action.
  for (const t of Object.values(body.triggers)) {
    if (t.type !== 'Request') t.runtimeConfiguration = { concurrency: { runs: 1 } };
  }
  return {
    properties: {
      connectionReferences: {
        shared_sharepointonline: {
          runtimeSource: 'invoker',
          connection: { connectionReferenceLogicalName: CONNECTION },
          api: { name: 'shared_sharepointonline' },
        },
      },
      definition: {
        $schema: 'https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#',
        contentVersion: '1.0.0.0',
        parameters: { $connections: { defaultValue: {}, type: 'Object' }, $authentication: { defaultValue: {}, type: 'SecureObject' } },
        ...body,
        outputs: {},
      },
      templateName: null,
    },
    schemaVersion: '1.0.0.0',
  };
}

const jsonName = (f) => `Workflows/${f.file}-${f.id.toUpperCase()}.json`;
const XML = '<?xml version="1.0" encoding="utf-8"?>';
const XSI = 'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"';

function solutionFiles() {
  const workflows = FLOWS.map((f) => `<Workflow WorkflowId="{${f.id}}" Name="${f.name}"><JsonFileName>/${jsonName(f)}</JsonFileName><Type>1</Type><Subprocess>0</Subprocess><Category>5</Category><Mode>0</Mode><Scope>4</Scope><OnDemand>0</OnDemand><TriggerOnCreate>0</TriggerOnCreate><TriggerOnDelete>0</TriggerOnDelete><AsyncAutodelete>0</AsyncAutodelete><SyncWorkflowLogOnFailure>0</SyncWorkflowLogOnFailure><StateCode>0</StateCode><StatusCode>1</StatusCode><RunAs>1</RunAs><IsTransacted>1</IsTransacted><IntroducedVersion>1.0.0.0</IntroducedVersion><IsCustomizable>1</IsCustomizable><BusinessProcessType>0</BusinessProcessType><IsCustomProcessingStepAllowedForOtherPublishers>1</IsCustomProcessingStepAllowedForOtherPublishers><ModernFlowType>0</ModernFlowType><PrimaryEntity>none</PrimaryEntity><LocalizedNames><LocalizedName languagecode="1033" description="${f.name}" /></LocalizedNames></Workflow>`).join('');
  const roots = FLOWS.map((f) => `<RootComponent type="29" id="{${f.id}}" behavior="0" />`).join('');
  return {
    '[Content_Types].xml': `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/octet-stream" /><Default Extension="json" ContentType="application/octet-stream" /></Types>`,
    'customizations.xml': `<ImportExportXml ${XSI}><Entities></Entities><Roles></Roles><Workflows>${workflows}</Workflows><FieldSecurityProfiles></FieldSecurityProfiles><Templates /><EntityMaps /><EntityRelationships /><OrganizationSettings /><optionsets /><CustomControls /><EntityDataProviders /><connectionreferences><connectionreference connectionreferencelogicalname="${CONNECTION}"><connectionreferencedisplayname>SharePoint PLEX</connectionreferencedisplayname><connectorid>${API}</connectorid><iscustomizable>1</iscustomizable><promptingbehavior>0</promptingbehavior><statecode>0</statecode><statuscode>1</statuscode></connectionreference></connectionreferences><Languages><Language>1033</Language></Languages></ImportExportXml>`,
    'solution.xml': `<ImportExportXml version="9.2.26111.177" SolutionPackageVersion="9.2" languagecode="1033" generatedBy="CrmLive" ${XSI}><SolutionManifest><UniqueName>PLEXFlows</UniqueName><LocalizedNames><LocalizedName description="PLEX Flows" languagecode="1033" /></LocalizedNames><Descriptions /><Version>${VERSION}</Version><Managed>0</Managed><Publisher><UniqueName>Richard_Colbert</UniqueName><LocalizedNames><LocalizedName description="Richard_Colbert" languagecode="1033" /></LocalizedNames><Descriptions /><EMailAddress xsi:nil="true"></EMailAddress><SupportingWebsiteUrl xsi:nil="true"></SupportingWebsiteUrl><CustomizationPrefix>mr</CustomizationPrefix><CustomizationOptionValuePrefix>12469</CustomizationOptionValuePrefix><Addresses /></Publisher><RootComponents>${roots}</RootComponents><MissingDependencies /></SolutionManifest></ImportExportXml>`,
    ...Object.fromEntries(FLOWS.map((f) => [jsonName(f), JSON.stringify(flowJson(f), null, 2)])),
  };
}

// Uncompressed zip with forward-slash entry names, which solution import requires.
function zip(files) {
  const parts = [];
  const directory = [];
  let offset = 0;
  for (const [name, content] of Object.entries(files)) {
    const n = Buffer.from(name);
    const data = Buffer.from(content);
    const shared = Buffer.alloc(26);
    shared.writeUInt16LE(20, 0);
    shared.writeUInt16LE(0x21, 8);
    shared.writeUInt32LE(crc32(data), 10);
    shared.writeUInt32LE(data.length, 14);
    shared.writeUInt32LE(data.length, 18);
    shared.writeUInt16LE(n.length, 22);
    const local = Buffer.concat([Buffer.from('504b0304', 'hex'), shared, n, data]);
    const entry = Buffer.alloc(14);
    entry.writeUInt32LE(offset, 10);
    directory.push(Buffer.concat([Buffer.from('504b01021400', 'hex'), shared, entry, n]));
    parts.push(local);
    offset += local.length;
  }
  const dir = Buffer.concat(directory);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(directory.length, 8);
  end.writeUInt16LE(directory.length, 10);
  end.writeUInt32LE(dir.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...parts, dir, end]);
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const out = new URL('./dist/', import.meta.url);
  mkdirSync(out, { recursive: true });
  const file = new URL(`PLEXFlows_${VERSION.replaceAll('.', '_')}.zip`, out);
  writeFileSync(file, zip(solutionFiles()));
  console.log(`Wrote ${fileURLToPath(file)}`);
}
