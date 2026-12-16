import {exercises} from './catalog.js';

export const activities = ['club', 'strength', 'conditioning', 'recovery', 'other'];
export const equipment = ['barbell', 'dumbbells', 'kettlebell', 'band', 'box', 'bench', 'ball', 'pullup', 'rope', 'bag', 'bike', 'rower', 'other'];
export const exerciseById = new Map(exercises.map(exercise => [exercise.id, exercise]));
export const timezone = Intl.DateTimeFormat().resolvedOptions().timeZone;
export const uid = () => crypto.randomUUID();
export const range = (start, end, step = 1) => {
  const dates = [];
  for (let date = start; date <= end; date = shift(date, step)) dates.push(date);
  return dates;
};

export function today() {
  const date = new Date();
  return [date.getFullYear(), date.getMonth() + 1, date.getDate()]
    .map((part, index) => String(part).padStart(index ? 2 : 4, '0')).join('-');
}

export function shift(date, days) {
  const value = new Date(date + 'T00:00:00Z');
  value.setUTCDate(value.getUTCDate() + days);
  return value.toISOString().slice(0, 10);
}

export function monday(date) {
  const offset = (new Date(date + 'T00:00:00Z').getUTCDay() + 6) % 7;
  return shift(date, -offset);
}

export function inRange(date, start, end) {
  return date >= start && date <= end;
}

export const accountStateVersion = 2;

const emptyAccountFields = () => ({profile: null, commitments: [], plans: [], occurrences: [], progress: [], requests: [], drafts: []});

export function newState(account = false) {
  const legacy = {version: 1, revision: 0, periods: [], locations: [], series: [], sessions: [], logs: [], applied: []};
  return account ? {...legacy, ...emptyAccountFields(), version: accountStateVersion} : legacy;
}

const guestStore = 'sylar-mma';
let storageName = guestStore;
let connection;

export function useAccountStorage(id) {
  const name = guestStore + ':' + id;
  if (name !== storageName) {
    connection?.then(db => db.close()).catch(() => {});
    connection = undefined;
    storageName = name;
  }
}

function openDatabase(name) {
  return new Promise((resolve, reject) => {
    // Old account tabs must close before this upgrade. Once upgraded they cannot reopen with version 1.
    const request = indexedDB.open(name, name === guestStore ? 1 : 2);
    request.onupgradeneeded = event => {
      if (event.oldVersion === 0) request.result.createObjectStore('data');
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

function database(accountId) {
  if (accountId !== undefined && storageName !== guestStore + ':' + accountId) throw new Error('accountChanged');
  connection ??= openDatabase(storageName).then(db => {
    db.onversionchange = () => {
      db.close();
      connection = undefined;
    };
    return db;
  }).catch(error => {
    connection = undefined;
    throw error;
  });
  return connection;
}

function decodedLocalState(db, state) {
  const account = db.name !== guestStore;
  if (state === undefined) return newState(account);
  if (!object(state) || !Number.isSafeInteger(state.revision) || state.revision < 0) throw new Error('invalidBackup');
  if (!account && state.version === 1) return state;
  if (account) {
    const data = upgradePlannerData(state);
    return {...state, ...data};
  }
  throw new Error('invalidBackup');
}

function readState(db) {
  return new Promise((resolve, reject) => {
    const request = db.transaction('data').objectStore('data').get('state');
    request.onsuccess = () => {
      try {
        resolve(decodedLocalState(db, request.result));
      } catch (error) {
        reject(error);
      }
    };
    request.onerror = () => reject(request.error);
  });
}

export async function load(accountId) {
  return readState(await database(accountId));
}

export async function loadGuest() {
  const db = await openDatabase(guestStore);
  try {
    return await readState(db);
  } finally {
    db.close();
  }
}

export function backupData(state) {
  const {version, periods, locations, series, sessions, logs, applied} = state;
  const legacy = {version, periods, locations, series, sessions, logs, applied};
  if (version === 1) return legacy;
  if (version !== accountStateVersion) throw new Error('invalidBackup');
  const {profile, commitments, plans, occurrences, progress, requests, drafts} = state;
  return {...legacy, profile, commitments, plans, occurrences, progress, requests, drafts};
}

export function hasTrainingData(state) {
  return Boolean(state.periods.length || state.locations.length || state.series.length || state.sessions.length
    || state.logs.length || state.commitments?.length || state.plans?.length || state.occurrences?.length || state.progress?.length);
}

function writeState(db, update) {
  return new Promise((resolve, reject) => {
    const tx = db.transaction('data', 'readwrite', {durability: 'strict'});
    const store = tx.objectStore('data');
    const request = store.get('state');
    let result;
    let failure;
    request.onsuccess = () => {
      try {
        result = update(decodedLocalState(db, request.result));
        if (result) store.put(result, 'state');
      } catch (error) {
        failure = error;
        tx.abort();
      }
    };
    tx.oncomplete = () => resolve(result);
    tx.onabort = () => reject(failure ?? tx.error);
  });
}

// The revision check and write share one transaction so stale tabs cannot overwrite newer logs.
export async function commit(next, expectedRevision, accountId) {
  const db = await database(accountId);
  return writeState(db, current => {
    if (current.revision !== expectedRevision) throw new Error('stale');
    if (next.version !== current.version) throw new Error('invalidBackup');
    const data = db.name === guestStore ? backupData(next) : validatePlannerData(next);
    const updated = {...data, revision: expectedRevision + 1};
    if (db.name !== guestStore) {
      updated.sync = {base: current.sync?.base ?? 0, writeId: uid()};
    }
    return updated;
  });
}

export async function acceptRemote(expectedRevision, serverRevision, state, replaceLocal = false, accountId) {
  const db = await database(accountId);
  if (db.name === guestStore) throw new Error('invalidBackup');
  const data = upgradePlannerData(state);
  return writeState(db, current => {
    if (current.revision !== expectedRevision || (!replaceLocal && current.sync?.writeId)) return;
    return {...data, revision: current.revision + 1, sync: {base: serverRevision}};
  });
}

// The approval response covers exactly one cloud revision. Rebase a local edit made while
// that request was in flight by adding only the server's plan and new bookings.
export async function acceptPlanApproval(base, serverRevision, state, planId, accountId) {
  const data = validatePlannerData(state);
  const plan = data.plans.find(item => item.id === planId && item.approvedRevision === serverRevision);
  if (serverRevision !== base + 1 || !plan) return;
  return writeState(await database(accountId), current => {
    if (current.sync?.base !== base) return;
    let next = data;
    const pending = current.sync.writeId;
    if (pending) {
      const archived = new Set(data.plans.filter(item => item.status === 'archived').map(item => item.id));
      const plans = current.plans.map(item => item.status === 'active' && archived.has(item.id)
        ? {...item, status: 'archived'} : item);
      next = validatePlannerData({...current, plans: [...plans, plan],
        occurrences: [...current.occurrences, ...data.occurrences.filter(item => item.planId === planId)]});
    }
    return {...next, revision: current.revision + 1,
      sync: {base: serverRevision, ...(pending ? {writeId: uid()} : {})}};
  });
}

export async function markSynced(base, writeId, serverRevision, accountId) {
  return writeState(await database(accountId), current => {
    if (current.sync?.base !== base) return;
    const sync = current.sync.writeId === writeId
      ? {base: serverRevision} : {...current.sync, base: serverRevision};
    return {...current, sync};
  });
}

export function schedule(state, plan, repeatUntil) {
  if (repeatUntil && (!isDate(repeatUntil) || repeatUntil < plan.date || repeatUntil > shift(plan.date, 364))) {
    throw new Error('invalidRepeat');
  }
  const seriesId = repeatUntil ? uid() : null;
  if (seriesId) state.series.push({id: seriesId, first: plan, until: repeatUntil, cadence: 'weekly'});
  const dates = seriesId ? range(plan.date, repeatUntil, 7) : [plan.date];
  for (const date of dates) {
    const planned = {...plan, date};
    state.sessions.push({id: seriesId ? seriesId + ':' + date : uid(), seriesId, original: planned, planned, status: 'planned'});
  }
}

const isString = (value, length) => typeof value === 'string' && value.length <= length;
export const isDate = value => typeof value === 'string' && /^[1-9]\d{3}-\d\d-\d\d$/.test(value)
  && !Number.isNaN(Date.parse(value)) && new Date(value).toISOString().slice(0, 10) === value;
const isId = value => typeof value === 'string' && /^[a-zA-Z0-9][a-zA-Z0-9:_-]{0,127}$/.test(value);
const maybeId = value => value === null || isId(value);
const integer = (value, min, max) => Number.isInteger(value) && value >= min && value <= max;
const named = (value, max) => isString(value, max) && value.trim().length > 0;
const object = value => value !== null && typeof value === 'object' && !Array.isArray(value);
const list = (value, check, max = 25000) => Array.isArray(value) && value.length <= max && value.every(check);
const unique = values => new Set(values).size === values.length;
const records = (value, check) => list(value, item => object(item) && isId(item.id) && check(item))
  && unique(value.map(item => item.id));

function zone(value) {
  if (!named(value, 100)) return false;
  try {
    new Intl.DateTimeFormat('en', {timeZone: value});
    return true;
  } catch {
    return false;
  }
}

function validPlan(plan) {
  return object(plan) && named(plan.title, 120) && isDate(plan.date)
    && typeof plan.time === 'string' && /^(?:[01]\d|2[0-3]):[0-5]\d$/.test(plan.time)
    && zone(plan.timezone) && activities.includes(plan.activity)
    && integer(plan.duration, 1, 1440) && maybeId(plan.locationId) && maybeId(plan.periodId)
    && list(plan.exercises, id => exerciseById.has(id), 100) && isString(plan.notes, 4000);
}

export function validateBackup(file) {
  if (file?.format !== 'sylar-mma-backup' || file.version !== 1) throw new Error('invalidBackup');
  return validatePlannerData(file.data);
}

export function restorePlannerBackup(current, backup) {
  if (current.version === backup.version) return {...current, ...backup};
  if (current.version !== accountStateVersion || backup.version !== 1) throw new Error('invalidBackup');
  const {version: _legacyVersion, logs, ...legacy} = backup;
  const accountLogs = current.logs.filter(log => log.outcome !== undefined || log.category !== undefined);
  const accountLogIds = new Set(accountLogs.map(log => log.id));
  return {...current, ...legacy, logs: [...logs.filter(log => !accountLogIds.has(log.id)), ...accountLogs]};
}

export function upgradePlannerData(input) {
  const data = validatePlannerData(input);
  return data.version === 1 ? {...data, ...emptyAccountFields(), version: accountStateVersion} : data;
}

export function validatePlannerData(state) {
  const account = state?.version === accountStateVersion;
  if (!object(state) || (!account && state.version !== 1)
    || !records(state.periods, item => named(item.name, 120) && isString(item.goal, 4000)
      && isDate(item.start) && isDate(item.end) && item.start <= item.end && (item.competition === null || isDate(item.competition)))
    || !records(state.locations, item => named(item.name, 120) && list(item.equipment, key => equipment.includes(key), equipment.length)
      && unique(item.equipment) && isString(item.notes, 4000))
    || !records(state.series, item => validPlan(item.first) && item.cadence === 'weekly'
      && isDate(item.until) && inRange(item.until, item.first.date, shift(item.first.date, 364)))
    || !records(state.sessions, item => validPlan(item.original) && validPlan(item.planned)
      && maybeId(item.seriesId) && ['planned', 'skipped', 'removed'].includes(item.status))
    || !records(state.logs, item => validLog(item, account) && maybeId(item.sessionId))
    || !list(state.applied, value => typeof value === 'string' && /^[0-9a-f]{64}$/.test(value))
    || !unique(state.applied) || (account && !validAccountFields(state))) throw new Error('invalidBackup');

  const locations = new Set(state.locations.map(item => item.id));
  const periods = new Set(state.periods.map(item => item.id));
  const sessionIds = state.sessions.map(item => item.id);
  if (account) sessionIds.push(...state.occurrences.map(item => item.id));
  const sessions = new Set(sessionIds);
  const series = new Map(state.series.map(item => [item.id, item]));
  const linked = state.logs.flatMap(log => log.sessionId === null ? [] : [log.sessionId]);
  const validReferences = plan => (plan.locationId === null || locations.has(plan.locationId))
    && (plan.periodId === null || periods.has(plan.periodId));
  if (!state.series.every(item => validReferences(item.first))
    || !state.sessions.every(item => validReferences(item.original) && validReferences(item.planned)
      && (item.seriesId === null || (series.has(item.seriesId) && item.id === item.seriesId + ':' + item.original.date
        && inRange(item.original.date, series.get(item.seriesId).first.date, series.get(item.seriesId).until))))
    || !state.logs.every(validReferences) || sessions.size !== sessionIds.length
    || !linked.every(id => sessions.has(id)) || !unique(linked)
    || (account && !state.progress.every(({id}) => sessions.has(id)))) {
    throw new Error('invalidBackup');
  }
  return backupData(state);
}

export const outcomes = ['completed', 'partial', 'stopped-early', 'skipped', 'missed'];
export const categories = ['combat-sports', 'strength', 'conditioning', 'endurance', 'mobility', 'recovery', 'sport-recreation', 'other'];
const legacyActivities = {
  'combat-sports': 'club', strength: 'strength', conditioning: 'conditioning', endurance: 'conditioning',
  mobility: 'recovery', recovery: 'recovery', 'sport-recreation': 'other', other: 'other',
};
export const legacyActivity = category => Object.hasOwn(legacyActivities, category) ? legacyActivities[category] : 'other';
const exactTime = value => typeof value === 'string' && /^(?:[01]\d|2[0-3]):[0-5]\d$/.test(value);
const dateRange = item => isDate(item.start) && isDate(item.end) && item.start <= item.end;
const containsId = (items, id) => id === null || items.has(id);
const priority = value => ['essential', 'recommended', 'optional'].includes(value);

function validRequest(item) {
  if (!dateRange(item)) return false;
  if (item.kind === undefined) return true;
  const booking = row => object(row) && isDate(row.date) && inRange(row.date, item.start, item.end)
    && (row.time === null || exactTime(row.time)) && (row.minutes === null || integer(row.minutes, 1, 1440));
  return item.kind === 'create' && item.start <= '9999-12-18' && item.end === shift(item.start, 13)
    && zone(item.timezone) && ['en', 'bs'].includes(item.language)
    && object(item.context) && Object.keys(item.context).length <= 30
    && Object.entries(item.context).every(([key, value]) => named(key, 40) && isString(value, 1000))
    && list(item.classes, row => object(row) && named(row.alias, 48) && list(row.occurrenceIds, isId)
      && unique(row.occurrenceIds) && list(row.bookings, booking) && row.bookings.length === row.occurrenceIds.length)
    && unique(item.classes.map(row => row.alias))
    && list(item.places, row => object(row) && named(row.alias, 48) && isId(row.id)
      && list(row.equipment, key => equipment.includes(key), equipment.length))
    && unique(item.places.map(row => row.alias)) && list(item.busy, booking);
}

const questionnaireText = new Set([
  'pastActivities', 'primaryActivity', 'activityContext', 'priorities', 'goal', 'weeklyWindows',
  'restPreferences', 'clubSchedule', 'equipment', 'lifestyle', 'sex', 'limitations', 'competition', 'stance',
]);
const questionnaireNumber = {age: 130, daysPerWeek: 7, sessionMinutes: 1440};
const questionnaireMeasurement = {height: ['cm', 'in'], targetWeight: ['kg', 'lb']};

function validQuestionnaire(value) {
  return object(value) && Object.entries(value).every(([key, answer]) => {
    if (questionnaireText.has(key)) return isString(answer, 1000);
    if (Object.hasOwn(questionnaireNumber, key)) return integer(answer, 1, questionnaireNumber[key]);
    if (Object.hasOwn(questionnaireMeasurement, key)) {
      return object(answer) && Number.isFinite(answer.value) && answer.value > 0
        && questionnaireMeasurement[key].includes(answer.unit);
    }
    return false;
  });
}

function validVisit(visit) {
  return object(visit) && isDate(visit.lastDate)
    && (visit.invitationDate === null || (isDate(visit.invitationDate) && visit.invitationDate <= visit.lastDate));
}

function validProfile(profile) {
  return profile === null || (object(profile)
    && (profile.setupPath === null || ['ai', 'manual', 'tracking'].includes(profile.setupPath))
    && (profile.currentTraining === null || list(profile.currentTraining, label => named(label, 120), 100))
    && (profile.experience === null || named(profile.experience, 120))
    && zone(profile.timezone) && ['metric', 'imperial'].includes(profile.units)
    && (profile.trainingStatus === undefined || ['active', 'getting-started', 'returning'].includes(profile.trainingStatus))
    && (profile.questionnaire === undefined || validQuestionnaire(profile.questionnaire))
    && (profile.visit === undefined || validVisit(profile.visit))
    && records(profile.memberships, item => named(item.name, 120))
    && records(profile.weights, item => isDate(item.date) && Number.isFinite(item.value) && item.value > 0
      && ['kg', 'lb'].includes(item.unit)));
}

function validPrescription(item) {
  return object(item) && named(item.title, 120) && named(item.activity, 120) && categories.includes(item.category)
    && zone(item.timezone) && isString(item.notes, 4000)
    && (item.duration === null || integer(item.duration, 1, 1440))
    && (item.locationId === undefined || maybeId(item.locationId))
    && (item.steps === undefined || (list(item.steps, step => object(step) && isId(step.id) && named(step.title, 120)
      && (step.instructions === undefined || isString(step.instructions, 1000)), 100)
      && unique(item.steps.map(step => step.id))))
    && object(item.placement) && isDate(item.placement.date)
    && (item.placement.kind === 'day' || (item.placement.kind === 'exact' && exactTime(item.placement.time)));
}

function validAccountPlan(item) {
  if (!named(item.title, 120) || !dateRange(item) || !['active', 'upcoming', 'archived'].includes(item.status)) return false;
  if (item.requestId === undefined) return true;
  const guide = item.handbook;
  const inside = row => object(row) && dateRange(row) && row.start >= item.start && row.end <= item.end;
  return isId(item.requestId) && integer(item.approvedRevision, 1, 2147483647)
    && list(item.classOccurrenceIds, isId) && unique(item.classOccurrenceIds)
    && named(item.goal, 2000) && object(guide)
    && ['description', 'strategy', 'rationale', 'outcome', 'progression'].every(key => named(guide[key], 2000))
    && ['considerations', 'recovery'].every(key => isString(guide[key], 2000))
    && list(guide.equipment, name => named(name, 120), 40)
    && list(item.weeks, row => inside(row) && named(row.focus, 400)
      && list(row.priorities, name => named(name, 400), 10), 3)
    && list(item.phases, row => inside(row) && named(row.name, 120), 14);
}

function validAccountFields(state) {
  if (!validProfile(state.profile)
    || !records(state.commitments, item => named(item.title, 120) && maybeId(item.membershipId))
    || !records(state.plans, validAccountPlan)
    || !records(state.occurrences, item => validPrescription(item.original) && validPrescription(item.planned)
      && maybeId(item.commitmentId) && maybeId(item.planId) && !(item.commitmentId && item.planId)
      && ['planned', 'skipped', 'removed'].includes(item.status)
      && (item.priority === undefined || priority(item.priority)))
    || !records(state.progress, item => maybeId(item.stepId)
      && records(item.steps, step => ['done', 'skipped'].includes(step.status)))
    || !records(state.requests, validRequest)
    || !records(state.drafts, item => named(item.title, 120) && maybeId(item.requestId) && object(item.proposal))) {
    return false;
  }

  const membershipIds = new Set(state.profile?.memberships.map(item => item.id));
  const commitmentIds = new Set(state.commitments.map(item => item.id));
  const planIds = new Set(state.plans.map(item => item.id));
  const requestIds = new Set(state.requests.map(item => item.id));
  const approvedRequests = state.plans.flatMap(item => item.requestId === undefined ? [] : [item.requestId]);
  const approved = state.plans.filter(item => item.status !== 'archived').sort((a, b) => a.start.localeCompare(b.start));
  return state.plans.filter(item => item.status === 'active').length <= 1
    && unique(approvedRequests) && approvedRequests.every(id => requestIds.has(id))
    && approved.every((item, index) => index === 0 || approved[index - 1].end < item.start)
    && state.commitments.every(item => containsId(membershipIds, item.membershipId))
    && state.occurrences.every(item => containsId(planIds, item.planId) && containsId(commitmentIds, item.commitmentId))
    && state.drafts.every(item => containsId(requestIds, item.requestId));
}

function validLog(log, account) {
  const quick = account && outcomes.includes(log.outcome);
  return named(log.title, 120) && isDate(log.date) && zone(log.timezone) && activities.includes(log.activity)
    && (log.outcome === undefined || quick) && (log.category === undefined || (account && categories.includes(log.category)))
    && (log.completionMethod === undefined || (account && log.completionMethod === 'quick'
      && log.outcome === 'completed' && isId(log.sessionId)))
    && (integer(log.duration, 1, 1440) || (quick && log.duration === null))
    && (integer(log.effort, 1, 10) || (quick && log.effort === null)) && isString(log.notes, 4000)
    && maybeId(log.locationId) && maybeId(log.periodId) && list(log.exercises, id => exerciseById.has(id), 100);
}

export function readOccurrences(state) {
  const prescription = item => ({...item, placement: {kind: 'exact', date: item.date, time: item.time},
    category: categories.includes(item.activity) ? item.activity : null});
  const legacy = state.sessions.map(item => ({...item, legacy: true, planId: null, commitmentId: null,
    original: prescription(item.original), planned: prescription(item.planned)}));
  return [...legacy, ...(state.occurrences ?? [])];
}

// Project known fields in a fixed key order for portable comparisons and revision IDs.
function cleanPlan({title, date, time, timezone, activity, duration, locationId, periodId, exercises, notes}) {
  return {title, date, time, timezone, activity, duration, locationId, periodId, exercises, notes};
}

export function samePlan(left, right) {
  return JSON.stringify(cleanPlan(left)) === JSON.stringify(cleanPlan(right));
}

function revisionRows(rows) {
  return rows.map(({id, planned}) => ({id, planned: cleanPlan(planned)}))
    .sort((a, b) => a.id.localeCompare(b.id, 'en'));
}

export function exportPlan(state, scope, feedbackIds, feedback) {
  const base = revisionRows(state.sessions.filter(item => item.status === 'planned' && matchesScope(item.planned, scope)));
  return {
    format: 'sylar-mma-plan', version: 1, scope,
    period: state.periods.find(item => item.id === scope.periodId) ?? null,
    locations: state.locations.map(({id, name, equipment}) => ({id, name, equipment})),
    base, sessions: base,
    feedback: {notes: feedback, logs: state.logs.filter(log => feedbackIds.includes(log.id))},
  };
}

function matchesScope(plan, {periodId, start, end}) {
  return plan.periodId === periodId && inRange(plan.date, start, end);
}

export async function inspectRevision(state, file) {
  const scope = file?.scope;
  const validRows = rows => records(rows, item => validPlan(item.planned) && matchesScope(item.planned, scope));
  if (file?.format !== 'sylar-mma-plan' || file.version !== 1 || !object(scope) || !maybeId(scope.periodId)
    || !isDate(scope.start) || !isDate(scope.end) || scope.start > scope.end || !validRows(file.base)
    || !validRows(file.sessions)) throw new Error('invalidRevision');
  if (scope.periodId !== null && !state.periods.some(item => item.id === scope.periodId)) throw new Error('missingPeriod');
  if (file.sessions.some(({planned}) => planned.locationId !== null && !state.locations.some(item => item.id === planned.locationId))) {
    throw new Error('missingLocation');
  }

  const base = revisionRows(file.base);
  const desired = revisionRows(file.sessions);
  const hashInput = JSON.stringify([scope.periodId, scope.start, scope.end, base, desired]);
  const bytes = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(hashInput));
  const fingerprint = Array.from(new Uint8Array(bytes), byte => byte.toString(16).padStart(2, '0')).join('');
  if (state.applied.includes(fingerprint)) return {fingerprint, changes: [], applied: true};

  const before = new Map(base.map(row => [row.id, row.planned]));
  const after = new Map(desired.map(row => [row.id, row.planned]));
  const current = new Map(state.sessions.map(row => [row.id, row]));
  const equal = (left, right) => JSON.stringify(left) === JSON.stringify(right);
  const changes = [];
  for (const id of new Set([...before.keys(), ...after.keys()])) {
    const original = before.get(id);
    const proposed = after.get(id);
    if (equal(original, proposed)) continue;
    const existing = current.get(id);
    const live = existing?.status === 'planned' ? cleanPlan(existing.planned) : undefined;
    if (equal(live, proposed) && existing?.status !== 'skipped') continue;
    const conflict = original ? !equal(live, original) : Boolean(existing);
    const kind = !original ? 'add' : !proposed ? 'remove'
      : original.date !== proposed.date || original.time !== proposed.time || original.timezone !== proposed.timezone ? 'move' : 'change';
    changes.push({id, original, proposed, live, conflict, kind});
  }
  return {fingerprint, changes, applied: false};
}

export function applyRevision(state, revision) {
  for (const change of revision.changes) {
    if (change.conflict) continue;
    const current = state.sessions.find(item => item.id === change.id);
    if (!current) {
      state.sessions.push({id: change.id, seriesId: null, planned: change.proposed, original: change.proposed, status: 'planned'});
    } else if (change.proposed) {
      current.planned = change.proposed;
    } else {
      current.status = 'removed';
    }
  }
  if (revision.changes.every(change => !change.conflict)) state.applied.push(revision.fingerprint);
}
