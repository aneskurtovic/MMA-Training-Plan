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

export function newState() {
  return {version: 1, revision: 0, periods: [], locations: [], series: [], sessions: [], logs: [], applied: []};
}

let connection;
function database() {
  connection ??= new Promise((resolve, reject) => {
    const request = indexedDB.open('sylar-mma', 1);
    request.onupgradeneeded = () => request.result.createObjectStore('data');
    request.onsuccess = () => {
      request.result.onversionchange = () => {
        request.result.close();
        connection = null;
      };
      resolve(request.result);
    };
    request.onerror = () => {
      connection = null;
      reject(request.error);
    };
  });
  return connection;
}

export async function load() {
  const db = await database();
  return new Promise((resolve, reject) => {
    const request = db.transaction('data').objectStore('data').get('state');
    request.onsuccess = () => resolve(request.result ?? newState());
    request.onerror = () => reject(request.error);
  });
}

// The revision check and write share one transaction so stale tabs cannot overwrite newer logs.
export async function commit(next, expectedRevision) {
  const db = await database();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('data', 'readwrite', {durability: 'strict'});
    const store = tx.objectStore('data');
    const request = store.get('state');
    let stale = false;
    request.onsuccess = () => {
      if ((request.result?.revision ?? 0) !== expectedRevision) {
        stale = true;
        tx.abort();
        return;
      }
      store.put({...next, revision: expectedRevision + 1}, 'state');
    };
    tx.oncomplete = () => resolve({...next, revision: expectedRevision + 1});
    tx.onabort = () => reject(stale ? new Error('stale') : tx.error);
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
  const state = file?.data;
  if (file?.format !== 'sylar-mma-backup' || file.version !== 1 || !object(state) || state.version !== 1
    || !records(state.periods, item => named(item.name, 120) && isString(item.goal, 4000)
      && isDate(item.start) && isDate(item.end) && item.start <= item.end && (item.competition === null || isDate(item.competition)))
    || !records(state.locations, item => named(item.name, 120) && list(item.equipment, key => equipment.includes(key), equipment.length)
      && unique(item.equipment) && isString(item.notes, 4000))
    || !records(state.series, item => validPlan(item.first) && item.cadence === 'weekly'
      && isDate(item.until) && inRange(item.until, item.first.date, shift(item.first.date, 364)))
    || !records(state.sessions, item => validPlan(item.original) && validPlan(item.planned)
      && maybeId(item.seriesId) && ['planned', 'skipped', 'removed'].includes(item.status))
    || !records(state.logs, item => validLog(item) && maybeId(item.sessionId))
    || !list(state.applied, value => typeof value === 'string' && /^[0-9a-f]{64}$/.test(value))
    || !unique(state.applied)) throw new Error('invalidBackup');

  const locations = new Set(state.locations.map(item => item.id));
  const periods = new Set(state.periods.map(item => item.id));
  const sessions = new Set(state.sessions.map(item => item.id));
  const series = new Map(state.series.map(item => [item.id, item]));
  const linked = state.logs.flatMap(log => log.sessionId === null ? [] : [log.sessionId]);
  const validReferences = plan => (plan.locationId === null || locations.has(plan.locationId))
    && (plan.periodId === null || periods.has(plan.periodId));
  if (!state.series.every(item => validReferences(item.first))
    || !state.sessions.every(item => validReferences(item.original) && validReferences(item.planned)
      && (item.seriesId === null || (series.has(item.seriesId) && item.id === item.seriesId + ':' + item.original.date
        && inRange(item.original.date, series.get(item.seriesId).first.date, series.get(item.seriesId).until))))
    || !state.logs.every(validReferences) || !linked.every(id => sessions.has(id)) || !unique(linked)) {
    throw new Error('invalidBackup');
  }
  return state;
}

function validLog(log) {
  return named(log.title, 120) && isDate(log.date) && zone(log.timezone) && activities.includes(log.activity)
    && integer(log.duration, 1, 1440) && integer(log.effort, 1, 10) && isString(log.notes, 4000)
    && maybeId(log.locationId) && maybeId(log.periodId) && list(log.exercises, id => exerciseById.has(id), 100);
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
