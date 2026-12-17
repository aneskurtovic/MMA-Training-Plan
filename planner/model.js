import {exercises} from './catalog.js';
import {orderedJSON} from './serialization.js';
import {reconcile, resolveConflict, sameConflict} from './reconcile.js';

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

export const accountStateVersion = 3;

const emptyAccountFields = () => ({profile: null, commitments: [], plans: [], occurrences: [], progress: [], requests: [], drafts: []});

const emptyPhaseFourFields = () => ({
  clubOptions: [], restDays: [], templates: [], weekCheckIns: [], weekReminder: false, dismissedWeekReminder: null,
});

export function newState(account = false) {
  const legacy = {version: 1, revision: 0, periods: [], locations: [], series: [], sessions: [], logs: [], applied: []};
  return account ? {...legacy, ...emptyAccountFields(), ...emptyPhaseFourFields(), version: accountStateVersion} : legacy;
}

const guestStore = 'sylar-mma';
let storageName = guestStore;
const deletedStores = new Set();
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
    // Older tabs must close before an account upgrade. They cannot reopen the newer database.
    const request = indexedDB.open(name, name === guestStore ? 1 : accountStateVersion);
    request.onupgradeneeded = event => {
      if (event.oldVersion === 0) request.result.createObjectStore('data');
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

export async function purgeAccountStorage(id) {
  const name = guestStore + ':' + id;
  deletedStores.add(name);
  if (storageName === name) {
    await connection?.then(db => db.close()).catch(() => {});
    connection = undefined;
  }
  return new Promise((resolve, reject) => {
    const request = indexedDB.deleteDatabase(name);
    request.onsuccess = () => resolve();
    request.onerror = () => reject(request.error);
    request.onblocked = () => reject(new Error('Account storage is open in another tab'));
  });
}

function database(accountId) {
  if (deletedStores.has(storageName)) throw new Error('accountDeleted');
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
  if (version !== 2 && version !== accountStateVersion) throw new Error('invalidBackup');
  const {profile, commitments, plans, occurrences, progress, requests, drafts} = state;
  const account = {...legacy, profile, commitments, plans, occurrences, progress, requests, drafts};
  if (version === 2) return account;
  const {clubOptions, restDays, templates, weekCheckIns, weekReminder, dismissedWeekReminder} = state;
  return {...account, clubOptions, restDays, templates, weekCheckIns, weekReminder, dismissedWeekReminder};
}

export function hasTrainingData(state) {
  return Boolean(state.periods.length || state.locations.length || state.series.length || state.sessions.length
    || state.logs.length || state.commitments?.length || state.plans?.length || state.occurrences?.length || state.progress?.length
    || state.clubOptions?.length || state.restDays?.length || state.templates?.length || state.weekCheckIns?.length);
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
      updated.sync = {...current.sync, base: current.sync?.base ?? 0, writeId: uid()};
    }
    return updated;
  });
}

const cloudData = state => state ? upgradePlannerData(state) : backupData(newState(true));

export async function acceptRemote(expectedRevision, serverRevision, state, accountId) {
  return writeState(await database(accountId), current => {
    if (current.revision !== expectedRevision || current.sync?.writeId) return;
    const data = cloudData(state);
    const review = reconcile(data, data, data, validatePlannerData, current.sync?.conflicts);
    return {...data, revision: current.revision + 1, sync: {base: serverRevision, snapshot: data, conflicts: review.conflicts}};
  });
}

export async function stageSync(expectedRevision, accountId) {
  return writeState(await database(accountId), current => {
    if (current.sync?.flight) return current;
    if (current.revision !== expectedRevision || !current.sync?.writeId) return;
    const {base, writeId} = current.sync;
    const flight = {revision: base, writeId, state: backupData(current)};
    return {...current, sync: {...current.sync, flight}};
  });
}

export async function rebaseSync(flight, serverRevision, state, accountId) {
  return writeState(await database(accountId), current => {
    if (current.sync?.flight?.writeId !== flight.writeId) return;
    const remote = cloudData(state);
    const base = current.sync.snapshot ?? (flight.revision === 0 ? cloudData(null) : undefined);
    const {state: data, conflicts, pending} = reconcile(base, backupData(current), remote,
      validatePlannerData, current.sync.conflicts);
    return {...data, revision: current.revision + 1, sync: {
      base: serverRevision, snapshot: remote, conflicts, ...(pending ? {writeId: uid()} : {}),
    }};
  });
}

export async function markSynced(flight, serverRevision, accountId) {
  return writeState(await database(accountId), current => {
    if (current.sync?.flight?.writeId !== flight.writeId) return;
    const {flight: _flight, writeId, ...rest} = current.sync;
    return {...current, sync: {...rest, base: serverRevision, snapshot: flight.state,
      ...(writeId !== flight.writeId ? {writeId} : {}),
    }};
  });
}

export async function resolveSyncConflict(reviewed, useLocal, accountId) {
  return writeState(await database(accountId), current => {
    const conflict = current.sync?.conflicts?.find(item => item.id === reviewed.id);
    if (!conflict || !sameConflict(conflict, reviewed) || current.sync.flight) return;
    const before = backupData(current);
    const data = validatePlannerData(resolveConflict(before, conflict, useLocal));
    const conflicts = current.sync.conflicts.filter(item => item.id !== conflict.id);
    return {...data, revision: current.revision + 1, sync: {
      ...current.sync, conflicts, ...(sameConflict(before, data) ? {} : {writeId: uid()}),
    }};
  });
}

export async function acceptPlanTransition(before, serverRevision, state, accountId) {
  const base = before.sync?.base;
  if (serverRevision !== base + 1) return;
  const remote = validatePlannerData(state);
  return writeState(await database(accountId), current => {
    if (current.sync?.base !== base || current.sync.flight) return;
    const {state: data, conflicts, pending} = reconcile(backupData(before), backupData(current), remote,
      validatePlannerData, current.sync.conflicts);
    return {...data, revision: current.revision + 1, sync: {
      base: serverRevision, snapshot: remote, conflicts, ...(pending ? {writeId: uid()} : {}),
    }};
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
  if (current.version === accountStateVersion && backup.version === 2) {
    return {...current, ...upgradePlannerData(backup)};
  }
  if (current.version === backup.version) return {...current, ...backup};
  if (current.version !== accountStateVersion || backup.version !== 1) throw new Error('invalidBackup');
  const {version: _legacyVersion, logs, ...legacy} = backup;
  const accountLogs = current.logs.filter(log => log.outcome !== undefined || log.category !== undefined);
  const accountLogIds = new Set(accountLogs.map(log => log.id));
  return {...current, ...legacy, logs: [...logs.filter(log => !accountLogIds.has(log.id)), ...accountLogs]};
}

export function upgradePlannerData(input) {
  const data = validatePlannerData(input);
  if (data.version === accountStateVersion) return data;
  const account = data.version === 1 ? {...data, ...emptyAccountFields()} : data;
  return {...account, ...emptyPhaseFourFields(), version: accountStateVersion};
}

export function validatePlannerData(state) {
  const phaseFour = state?.version === accountStateVersion;
  const account = phaseFour || state?.version === 2;
  if (!object(state) || (!account && state.version !== 1)
    || !records(state.periods, item => named(item.name, 120) && isString(item.goal, 4000)
      && isDate(item.start) && isDate(item.end) && item.start <= item.end && (item.competition === null || isDate(item.competition)))
    || !records(state.locations, item => named(item.name, 120) && list(item.equipment, key => equipment.includes(key), equipment.length)
      && unique(item.equipment) && isString(item.notes, 4000))
    || !records(state.series, item => validPlan(item.first) && item.cadence === 'weekly'
      && isDate(item.until) && inRange(item.until, item.first.date, shift(item.first.date, 364)))
    || !records(state.sessions, item => validPlan(item.original) && validPlan(item.planned)
      && maybeId(item.seriesId) && ['planned', 'skipped', 'removed'].includes(item.status)
      && (item.calendar === undefined || (phaseFour && object(item.calendar)
        && validPrescription(item.calendar.planned, true, true) && validCalendarEdit(item.calendar))))
    || !records(state.logs, item => validLog(item, account, phaseFour) && maybeId(item.sessionId))
    || !list(state.applied, value => typeof value === 'string' && /^[0-9a-f]{64}$/.test(value))
    || !unique(state.applied) || (account && !validAccountFields(state, phaseFour))) throw new Error('invalidBackup');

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
    || (account && !state.progress.every(({id}) => sessions.has(id)))
    || (phaseFour && !validPhaseFourFields(state, sessions))) {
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
export const priorities = ['essential', 'recommended', 'optional'];
const priority = value => priorities.includes(value);

function validRequest(item) {
  if (!dateRange(item)) return false;
  if (item.kind === undefined) return true;
  const booking = row => object(row) && isDate(row.date) && inRange(row.date, item.start, item.end)
    && (row.time === null || exactTime(row.time)) && (row.minutes === null || integer(row.minutes, 1, 1440));
  const scope = item.scope;
  const workspace = item.kind === 'workspace' && item.end <= '9999-12-29'
    && Date.parse(item.end) - Date.parse(item.start) <= 365 * 86400000
    && object(scope) && scope.start === item.start && scope.end === item.end && scope.timezone === item.timezone
    && ['create', 'competition', 'remaining', 'week', 'continue', 'replace', 'convert'].includes(scope.intent)
    && (scope.planId === undefined || isId(scope.planId))
    && (scope.baseline === undefined || list(scope.baseline, row => typeof row === 'string'))
    && list(scope.occurrenceIds, isId, 600) && unique(scope.occurrenceIds)
    && list(scope.classChoiceIds, isId) && unique(scope.classChoiceIds)
    && (scope.competition === undefined || validCompetition(scope.competition, item))
    && typeof item.openDuration === 'boolean' && isString(item.brief, 1000)
    && [item.targets, item.options].every(rows => records(rows, row => named(row.alias, 48)
      && priority(row.priority) && validPrescription(row.planned, true)) && unique(rows.map(row => row.alias)));
  return (workspace || (item.kind === 'create' && item.start <= '9999-12-18' && item.end === shift(item.start, 13)))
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
    && (profile.temporaryTraining === undefined || records(profile.temporaryTraining, row =>
      named(row.value, 500) && dateRange(row)))
    && records(profile.memberships, item => named(item.name, 120))
    && records(profile.weights, item => isDate(item.date) && Number.isFinite(item.value) && item.value > 0
      && ['kg', 'lb'].includes(item.unit)));
}

const loadUnit = value => ['kg', 'lb'].includes(value);
const loadAmount = value => Number.isFinite(value) && value >= 0 && value <= 100000;
const markStatus = value => ['done', 'skipped'].includes(value);
const measurements = row => (row.reps === undefined || integer(row.reps, 0, 10000))
  && (row.load === undefined ? row.unit === undefined : loadAmount(row.load) && loadUnit(row.unit));

function validResults(value) {
  return records(value, row => named(row.exercise, 120)
    && list(row.sets, set => object(set) && integer(set.index, 0, 99)
      && (set.status === undefined || markStatus(set.status)) && measurements(set)
      && (set.status !== undefined || set.reps !== undefined || set.load !== undefined), 100)
    && unique(row.sets.map(set => set.index)));
}

function validStep(step, phaseFour) {
  return object(step) && isId(step.id) && named(step.title, 120)
    && (step.instructions === undefined || isString(step.instructions, 1000))
    && (step.exercise === undefined || (phaseFour && named(step.exercise, 120)))
    && (step.target === undefined || (phaseFour && object(step.target)
      && integer(step.target.count, 1, 100) && measurements(step.target)));
}

function validPlacement(item, phaseFour) {
  return object(item) && isDate(item.date) && (item.kind === 'day'
    || (item.kind === 'exact' && exactTime(item.time))
    || (phaseFour && item.kind === 'window' && exactTime(item.start) && exactTime(item.end) && item.start < item.end)
    || (phaseFour && item.kind === 'week' && monday(item.date) === item.date));
}

function validPrescription(item, phaseFour = false, legacy = false) {
  return object(item) && named(item.title, 120) && named(item.activity, 120)
    && (categories.includes(item.category) || (legacy && item.category === null && activities.includes(item.activity)))
    && zone(item.timezone) && isString(item.notes, 4000)
    && (item.duration === null || integer(item.duration, 1, 1440))
    && (item.locationId === undefined || maybeId(item.locationId))
    && (item.periodId === undefined || maybeId(item.periodId))
    && (item.exercises === undefined || list(item.exercises, id => exerciseById.has(id), 100))
    && (item.steps === undefined || (list(item.steps, step => validStep(step, phaseFour), 100)
      && unique(item.steps.map(step => step.id))))
    && validPlacement(item.placement, phaseFour);
}

function validCalendarEdit(item) {
  const replacement = item.replacement;
  return (item.priority === undefined || priority(item.priority))
    && (item.skipReason === undefined || isString(item.skipReason, 400))
    && (replacement === undefined || (object(replacement) && Object.keys(replacement).length === 1
      && (isId(replacement.occurrenceId) || isId(replacement.logId))));
}

function validPlanContent(item) {
  if (!object(item) || !named(item.title, 120) || !dateRange(item)) return false;
  const guide = item.handbook;
  const inside = row => object(row) && dateRange(row) && row.start >= item.start && row.end <= item.end;
  return (item.classOccurrenceIds === undefined || (list(item.classOccurrenceIds, isId) && unique(item.classOccurrenceIds)))
    && (item.goal === undefined || isString(item.goal, 2000))
    && (guide === undefined || (object(guide)
    && ['description', 'strategy', 'rationale', 'outcome', 'progression'].every(key => isString(guide[key], 2000))
    && ['considerations', 'recovery'].every(key => isString(guide[key], 2000))
    && list(guide.equipment, name => named(name, 120), 40)))
    && (item.weeks === undefined || (list(item.weeks, row => inside(row) && isString(row.focus, 400)
      && list(row.priorities, name => named(name, 400), 10)) && unique(item.weeks.map(row => row.start))))
    && (item.phases === undefined || list(item.phases, row => inside(row) && named(row.name, 120)))
    && (item.competition === undefined || validCompetition(item.competition, item))
    && (item.restDates === undefined || (list(item.restDates, date => isDate(date) && inRange(date, item.start, item.end), 366)
      && unique(item.restDates)))
    && (item.weeklyTargets === undefined || list(item.weeklyTargets, row => object(row) && isDate(row.weekStart)
      && monday(row.weekStart) === row.weekStart && row.weekStart <= item.end && shift(row.weekStart, 6) >= item.start
      && named(row.category, 120) && named(row.activity, 120) && integer(row.count, 1, 30) && priority(row.priority)
      && list(row.included, isId) && list(row.options, isId, 100)));
}

function validAccountPlan(item) {
  return validPlanContent(item) && ['active', 'upcoming', 'archived'].includes(item.status)
    && (item.reflection === undefined || (item.competition && item.status === 'archived' && object(item.reflection)
      && ['result', 'lesson', 'notes'].every(key => isString(item.reflection[key], 1000))))
    && (item.requestId === undefined || (isId(item.requestId) && integer(item.approvedRevision, 1, 2147483647)
      && typeof item.goal === 'string' && item.handbook && item.weeks && item.phases && item.classOccurrenceIds))
    && (item.continuedFrom === undefined || isId(item.continuedFrom))
    && (item.ended === undefined || (item.status === 'archived' && object(item.ended) && isDate(item.ended.effective)
      && ['completed', 'stopped', 'replaced', 'cancelled'].includes(item.ended.reason)))
    && (item.queued === undefined || (item.status === 'upcoming' && object(item.queued)
      && (item.queued.replaces === undefined || isId(item.queued.replaces))
      && list(item.queued.warnings, value => isString(value, 300))))
    && (item.suspensions === undefined || records(item.suspensions, row => isDate(row.start)
      && (row.end === null || (isDate(row.end) && row.start <= row.end)) && ['pause', 'camp-hold'].includes(row.reason)
      && (row.resumed === undefined || isDate(row.resumed))))
    && (item.versions === undefined || records(item.versions, row => isDate(row.effective) && validPlanContent(row.content)
      && (row.workouts === undefined || records(row.workouts, workout => priority(workout.priority) && validPrescription(workout.planned, true)))));
}

function validCompetition(row, range) {
  return object(row) && named(row.discipline, 120) && isDate(row.date) && inRange(row.date, range.start, range.end)
    && ['estimated', 'confirmed'].includes(row.dateStatus)
    && ['name', 'weightCategory', 'format', 'objectives', 'notes'].every(key => row[key] === undefined || isString(row[key], 1000))
    && (row.weighInDate === undefined || (isDate(row.weighInDate) && row.weighInDate <= row.date))
    && (row.rounds === undefined || integer(row.rounds, 1, 100));
}

function validDraftWorkout(row) {
  return object(row) && isId(row.id) && priority(row.priority) && validPrescription(row.planned, true);
}

function validWorkspaceOperation(row) {
  if (!object(row) || !isId(row.id)) return false;
  if (row.op === 'selectClass') return isId(row.occurrenceId) && priority(row.priority) && validPrescription(row.planned, true, true);
  if (row.op === 'add') return validDraftWorkout(row.workout) && row.id === row.workout.id;
  if (row.op !== 'replace' && row.op !== 'remove') return false;
  return row.targetId === row.id && validPrescription(row.before, true)
    && (row.op === 'remove' || (validDraftWorkout(row.workout) && row.id === row.workout.id));
}

function validWorkspaceDraft(row) {
  const { approved, multipart } = row;
  return ['en', 'bs'].includes(row.language) && (row.origin === undefined || object(row.origin)) && (row.document === undefined || object(row.document))
    && list(row.excluded, value => isString(value, 160), 1200) && unique(row.excluded)
    && object(row.edits) && object(row.mappings) && object(row.mappings.places) && object(row.mappings.classes)
    && [row.mappings.places, row.mappings.classes].every(map => Object.values(map).every(maybeId))
    && object(row.profileDecisions) && (row.appliedPlanId === undefined || maybeId(row.appliedPlanId))
    && (multipart === undefined || (object(multipart) && named(multipart.group, 48)
      && ['create', 'revise'].includes(multipart.kind) && integer(multipart.total, 2, 24) && object(multipart.parts)
      && Object.entries(multipart.parts).every(([key, value]) => integer(Number(key), 1, multipart.total) && object(value))))
    && (approved === undefined || (object(approved) && object(approved.scope) && dateRange(approved.scope)
      && zone(approved.scope.timezone)
      && ['create', 'competition', 'remaining', 'week', 'continue', 'replace', 'convert', 'standalone'].includes(approved.scope.intent)
      && (approved.scope.planId === undefined || isId(approved.scope.planId))
      && list(approved.scope.occurrenceIds, isId, 600) && list(approved.scope.classChoiceIds, isId)
      && list(approved.operations, validWorkspaceOperation, 600) && unique(approved.operations.map(row => row.id))
      && (approved.program === undefined || (validPlanContent(approved.program)
        && records(approved.program.workouts, validDraftWorkout)))));
}

function validDraft(item) {
  if (!named(item.title, 120) || !maybeId(item.requestId) || !object(item.proposal)) return false;
  const proposal = item.proposal;
  if (proposal.kind === 'ai-workspace') return validWorkspaceDraft(proposal);
  if (proposal.kind !== 'manual-plan') return true;
  return item.requestId === null && validPlanContent(proposal)
    && records(proposal.workouts, row => priority(row.priority) && validPrescription(row.planned, true))
    && (proposal.source === undefined || (object(proposal.source) && isId(proposal.source.id)
      && ['revise', 'repeat', 'continue'].includes(proposal.source.mode)))
    && (proposal.baseline === undefined || list(proposal.baseline, value => typeof value === 'string'));
}

function validAccountFields(state, phaseFour) {
  if (!validProfile(state.profile)
    || !records(state.commitments, item => named(item.title, 120) && maybeId(item.membershipId))
    || !records(state.plans, validAccountPlan)
    || !records(state.occurrences, item => validPrescription(item.original, phaseFour) && validPrescription(item.planned, phaseFour)
      && maybeId(item.commitmentId) && maybeId(item.planId) && !(item.commitmentId && item.planId)
      && ['planned', 'skipped', 'removed'].includes(item.status)
      && validCalendarEdit(item)
      && (item.clubOptionId === undefined || (phaseFour && isId(item.clubOptionId) && item.id === clubOccurrenceId(item.clubOptionId, item.original.placement.date)))
      && !item.projected)
    || !records(state.progress, item => maybeId(item.stepId)
      && records(item.steps, step => markStatus(step.status))
      && (item.results === undefined || (phaseFour && validResults(item.results))))
    || !records(state.requests, validRequest)
    || !records(state.drafts, validDraft)) {
    return false;
  }

  const membershipIds = new Set(state.profile?.memberships.map(item => item.id));
  const commitmentIds = new Set(state.commitments.map(item => item.id));
  const planIds = new Set(state.plans.map(item => item.id));
  const requestIds = new Set(state.requests.map(item => item.id));
  const approvedRequests = state.plans.flatMap(item => item.requestId === undefined ? [] : [item.requestId]);
  const approved = state.plans.filter(item => item.status !== 'archived').sort((a, b) => a.start.localeCompare(b.start));
  const active = approved.find(item => item.status === 'active');
  const cutovers = approved.filter(item => item.queued?.replaces !== undefined);
  const cutover = cutovers[0];
  return state.plans.filter(item => item.status === 'active').length <= 1
    && unique(approvedRequests) && approvedRequests.every(id => requestIds.has(id))
    && cutovers.length <= 1
    && (!cutover || (cutover.queued.replaces === active?.id && active.start < cutover.start && cutover.start <= active.end))
    && approved.every((item, index) => index === 0 || approved[index - 1].end < item.start
      || (item === cutover && approved[index - 1] === active))
    && state.commitments.every(item => containsId(membershipIds, item.membershipId))
    && state.occurrences.every(item => containsId(planIds, item.planId) && containsId(commitmentIds, item.commitmentId))
    && state.drafts.every(item => containsId(requestIds, item.requestId));
}

function validPhaseFourFields(state, sessions) {
  const commitments = new Set(state.commitments.map(item => item.id));
  if (!records(state.clubOptions, row => commitments.has(row.commitmentId) && row.id.length <= 100
    && ['fixed', 'choice'].includes(row.mode) && priority(row.priority) && validPrescription(row.prescription, true)
    && row.prescription.placement.kind !== 'week' && (row.end === null || isDate(row.end)))
    || !records(state.restDays, row => isDate(row.id) && isString(row.notes, 400))
    || !records(state.templates, row => validPrescription(row.prescription, true))
    || !records(state.weekCheckIns, row => isDate(row.id) && monday(row.id) === row.id
      && ['difficulty', 'recovery', 'realism', 'notes'].every(key => isString(row[key], 1000)))
    || typeof state.weekReminder !== 'boolean'
    || !(state.dismissedWeekReminder === null || isDate(state.dismissedWeekReminder))) {
    return false;
  }
  const logs = new Map(state.logs.map(log => [log.id, log]));
  const logsBySession = new Map(state.logs.map(log => [log.sessionId, log]));
  const creditedOccurrences = new Set();
  const creditedLogs = new Set();
  const options = new Map(state.clubOptions.map(row => [row.id, row]));
  if (!state.occurrences.every(row => row.clubOptionId === undefined
    || options.get(row.clubOptionId)?.commitmentId === row.commitmentId)) return false;
  for (const row of readOccurrences(state)) {
    const replacement = row.replacement;
    if (!replacement) continue;
    const log = 'logId' in replacement ? logs.get(replacement.logId) : logsBySession.get(replacement.occurrenceId);
    const source = 'occurrenceId' in replacement ? replacement.occurrenceId : log?.sessionId;
    if (('logId' in replacement && !log) || (source && (!sessions.has(source) || source === row.id || creditedOccurrences.has(source)))
      || (log && creditedLogs.has(log.id))) return false;
    if (source) creditedOccurrences.add(source);
    if (log) creditedLogs.add(log.id);
  }
  return true;
}

function validLog(log, account, phaseFour) {
  const quick = account && outcomes.includes(log.outcome);
  return named(log.title, 120) && isDate(log.date) && zone(log.timezone) && activities.includes(log.activity)
    && (log.outcome === undefined || quick) && (log.category === undefined || (account && categories.includes(log.category)))
    && (log.completionMethod === undefined || (account && log.completionMethod === 'quick'
      && log.outcome === 'completed' && isId(log.sessionId)))
    && (integer(log.duration, 1, 1440) || (quick && log.duration === null))
    && (integer(log.effort, 1, 10) || (quick && log.effort === null)) && isString(log.notes, 4000)
    && (log.results === undefined || (phaseFour && validResults(log.results)))
    && (log.classDetails === undefined || (phaseFour && object(log.classDetails)
      && (log.classDetails.focus === undefined || isString(log.classDetails.focus, 400))
      && (log.classDetails.rounds === undefined || integer(log.classDetails.rounds, 1, 1000))))
    && maybeId(log.locationId) && maybeId(log.periodId) && list(log.exercises, id => exerciseById.has(id), 100);
}

export const clubOccurrenceId = (optionId, date) => 'club:' + optionId + ':' + date;

export function clubOccurrence(option, date) {
  const prescription = {...option.prescription, placement: {...option.prescription.placement, date}};
  return {
    id: clubOccurrenceId(option.id, date), clubOptionId: option.id,
    commitmentId: option.commitmentId, planId: null, priority: option.priority,
    status: 'planned', original: prescription, planned: prescription,
  };
}

function onClubDate(option, date) {
  const first = option.prescription.placement.date;
  return date >= first && (!option.end || date <= option.end)
    && new Date(first + 'T00:00Z').getUTCDay() === new Date(date + 'T00:00Z').getUTCDay();
}

export function readOccurrences(state, bounds) {
  const prescription = item => ({...item, placement: {kind: 'exact', date: item.date, time: item.time},
    category: categories.includes(item.activity) ? item.activity : null});
  const legacy = state.sessions.map(item => ({...item, legacy: true, planId: null, commitmentId: null,
    original: prescription(item.original), planned: item.calendar?.planned ?? prescription(item.planned),
    priority: item.calendar?.priority, skipReason: item.calendar?.skipReason, replacement: item.calendar?.replacement}));
  const saved = [...legacy, ...(state.occurrences ?? [])];
  if (!bounds || !isDate(bounds.start) || !isDate(bounds.end)) return saved;
  const slots = savedClubSlots(saved);
  const projected = [];
  for (const option of state.clubOptions ?? []) {
    if (option.mode !== 'fixed') continue;
    const first = option.prescription.placement.date;
    const start = first > bounds.start ? first : bounds.start;
    const end = option.end && option.end < bounds.end ? option.end : bounds.end;
    if (start > end) continue;
    const days = (new Date(first + 'T00:00Z').getUTCDay() - new Date(start + 'T00:00Z').getUTCDay() + 7) % 7;
    for (let date = shift(start, days); isDate(date) && date <= end; date = shift(date, 7)) {
      const item = clubOccurrence(option, date);
      if (!slots.has(item)) {
        slots.add(item);
        projected.push({...item, projected: true});
      }
    }
  }
  return [...saved, ...projected];
}

export function findOccurrence(state, id) {
  const date = id.slice(-10);
  const bounds = id.startsWith('club:') && isDate(date) ? {start: date, end: date} : undefined;
  return readOccurrences(state, bounds).find(item => item.id === id);
}

export function retainOccurrence(state, id) {
  const item = findOccurrence(state, id);
  if (!item?.projected) return item;
  const {projected: _projected, ...saved} = item;
  state.occurrences.push(saved);
  return saved;
}

function savedClubSlots(rows) {
  const ids = new Set(rows.map(item => item.id));
  const key = ({commitmentId, original: {placement, timezone}}) => JSON.stringify([
    commitmentId, timezone, placement.date, placement.kind,
    placement.time ?? placement.start ?? null, placement.end ?? null,
  ]);
  const slots = new Set(rows.filter(item => item.commitmentId).map(key));
  return {
    has: item => ids.has(item.id) || slots.has(key(item)),
    add: item => slots.add(key(item)),
  };
}

export function clubChoices(state, start, end) {
  const slots = savedClubSlots(readOccurrences(state, {start, end}));
  return (state.clubOptions ?? []).filter(option => option.mode === 'choice').flatMap(option =>
    range(start, end).filter(date => onClubDate(option, date)).map(date => clubOccurrence(option, date))
      .filter(item => !slots.has(item)));
}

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
