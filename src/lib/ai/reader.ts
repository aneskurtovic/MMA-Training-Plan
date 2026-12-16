import {
  calendarWeeks, draftFormat, draftVersion, exchangeCategories, priorities,
  type DateRange, type DraftReview, type Finding, type Handbook, type PlanRequest,
  type Priority, type ReviewBooking, type ReviewCalendar,
} from './contract';
import { calendarBookings, calendarFindings } from './reader/calendar';
import type { LoadUnit, Prescription, SetTarget, Step } from '../training/planner';

type Row = Record<string, unknown>;
type Workout = Pick<Prescription, 'title' | 'activity' | 'category' | 'duration'> & { steps: Step[] };
const maxInput = 256_000;
const maxBookings = 100;

export class InvalidDraft extends Error {
  constructor(readonly finding: Finding) { super(finding.code); }
}

export function fail(code: string, path: string, ...values: string[]): never {
  throw new InvalidDraft({ severity: 'error', code, path, values });
}

export function decode(input: string): unknown {
  if (input.length > maxInput) fail('size', '$');
  const content = input.trim();
  const fence = /^\x60\x60\x60(?:json)?[ \t]*\r?\n([\s\S]*?)\r?\n\x60\x60\x60$/i.exec(content);
  const json = fence ? fence[1] : content;
  let decoded: unknown;
  try {
    decoded = JSON.parse(json);
  } catch {
    fail('json', '$');
  }

  // Inspect JSON tokens after parsing, since JSON.parse keeps only the last duplicate.
  const objects: (Set<string> | null)[] = [];
  for (const match of json.matchAll(/"(?:[^"\\]|\\.)*"|[{}\[\]]/g)) {
    const token = match[0];
    if (token === '{' || token === '[') {
      objects.push(token === '{' ? new Set() : null);
      if (objects.length > 30) fail('depth', '$');
    } else if (token === '}' || token === ']') {
      objects.pop();
    } else if (objects.at(-1) && /^\s*:/.test(json.slice(match.index + token.length))) {
      const key: string = JSON.parse(token);
      const keys = objects.at(-1)!;
      if (keys.has(key)) fail('duplicateField', '$', key);
      keys.add(key);
    }
  }
  return decoded;
}

export function shape(value: unknown, path: string, allowed: readonly string[]): Row {
  if (value === null || typeof value !== 'object' || Array.isArray(value)) fail('object', path);
  const row = value as Row;
  for (const key of Object.keys(row)) {
    if (!allowed.includes(key)) fail('unknownField', path, key);
  }
  return row;
}

export function text(value: unknown, path: string, max: number, empty = false): string {
  if (typeof value !== 'string' || value.length > max || (!empty && !value.trim())) {
    fail(empty ? 'shortText' : 'text', path, String(max));
  }
  return value.trim();
}

export function list(value: unknown, path: string, max: number, min = 0): unknown[] {
  if (!Array.isArray(value) || value.length < min || value.length > max) {
    fail('list', path, String(min), String(max));
  }
  return value;
}

export function integer(value: unknown, path: string, min: number, max: number): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < min || value > max) {
    fail('integer', path, String(min), String(max));
  }
  return value;
}

export function key(value: unknown, path: string): string {
  if (typeof value !== 'string' || !/^[\da-z][\da-z_-]{0,47}$/i.test(value)) fail('key', path);
  return value;
}

export function date(value: unknown, path: string, range: DateRange): string {
  if (typeof value !== 'string' || !/^[1-9]\d{3}-\d{2}-\d{2}$/.test(value)) fail('date', path);
  const parsed = new Date(value + 'T00:00:00Z');
  if (!Number.isFinite(parsed.valueOf()) || parsed.toISOString().slice(0, 10) !== value) fail('date', path);
  if (value < range.start || value > range.end) fail('dateRange', path, range.start, range.end);
  return value;
}

export function time(value: unknown, path: string): string {
  if (typeof value !== 'string' || !/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(value)) fail('time', path);
  return value;
}

function readHandbook(value: unknown): Handbook {
  const path = 'plan.handbook';
  const row = shape(value, path, [
    'description', 'strategy', 'rationale', 'outcome', 'equipment', 'considerations', 'progression', 'recovery',
  ]);
  return {
    description: text(row.description, path + '.description', 2000),
    strategy: text(row.strategy, path + '.strategy', 2000),
    rationale: text(row.rationale, path + '.rationale', 2000),
    outcome: text(row.outcome, path + '.outcome', 2000),
    equipment: list(row.equipment, path + '.equipment', 40).map((entry, index) =>
      text(entry, path + '.equipment.' + index, 120)),
    considerations: text(row.considerations, path + '.considerations', 2000, true),
    progression: text(row.progression, path + '.progression', 2000),
    recovery: text(row.recovery, path + '.recovery', 2000, true),
  };
}

function readWeeks(value: unknown, range: DateRange) {
  const expected = calendarWeeks(range.start, range.end);
  if (!Array.isArray(value) || value.length !== expected.length) {
    fail('weeks', 'plan.weeks', String(expected.length));
  }
  return value.map((entry, index) => {
    const path = 'plan.weeks.' + index;
    const row = shape(entry, path, ['start', 'end', 'focus', 'priorities']);
    const {start, end} = expected[index];
    if (row.start !== start || row.end !== end) fail('weekRange', path, start, end);
    return {
      start, end, focus: text(row.focus, path + '.focus', 400),
      priorities: list(row.priorities, path + '.priorities', 10, 1).map((entry, index) =>
        text(entry, path + '.priorities.' + index, 400)),
    };
  });
}

function readPhases(value: unknown, range: DateRange) {
  if (value === undefined) return [];
  let previousEnd = '';
  return list(value, 'plan.phases', 14).map((entry, index) => {
    const path = 'plan.phases.' + index;
    const row = shape(entry, path, ['name', 'start', 'end']);
    const start = date(row.start, path + '.start', range);
    const end = date(row.end, path + '.end', range);
    if (end < start || start <= previousEnd) fail('phaseRange', path);
    previousEnd = end;
    return { name: text(row.name, path + '.name', 120), start, end };
  });
}

function exerciseStep(value: unknown, path: string, id: string, language: PlanRequest['language']): Step {
  const row = shape(value, path, [
    'name', 'catalogId', 'sets', 'reps', 'load', 'restSeconds', 'durationSeconds', 'distanceMeters', 'notes',
  ]);
  const title = text(row.name, path + '.name', 120);
  if (row.catalogId !== undefined) key(row.catalogId, path + '.catalogId');
  const details: string[] = [];
  const bs = language === 'bs';
  const target: SetTarget | undefined = row.sets === undefined ? undefined
    : { count: integer(row.sets, path + '.sets', 1, 100) };
  if (row.reps !== undefined) {
    let reps: string | undefined;
    if (typeof row.reps === 'number') {
      const value = integer(row.reps, path + '.reps', 1, 1000);
      if (target) target.reps = value;
      else reps = String(value);
    } else {
      const range = shape(row.reps, path + '.reps', ['min', 'max']);
      const min = integer(range.min, path + '.reps.min', 1, 1000);
      const max = integer(range.max, path + '.reps.max', min, 1000);
      reps = min + '–' + max;
    }
    if (reps !== undefined) details.push((bs ? 'Ponavljanja ' : 'Reps ') + reps);
  }
  if (row.load !== undefined) {
    const load = shape(row.load, path + '.load', ['value', 'unit']);
    if (typeof load.value !== 'number' || !Number.isFinite(load.value) || load.value <= 0 || load.value > 10000) {
      fail('load', path + '.load.value');
    }
    if (load.unit !== 'kg' && load.unit !== 'lb') fail('unit', path + '.load.unit');
    if (target) {
      target.load = load.value;
      target.unit = load.unit as LoadUnit;
    } else {
      details.push((bs ? 'Opterećenje ' : 'Load ') + load.value + ' ' + load.unit);
    }
  }
  if (row.restSeconds !== undefined) {
    details.push((bs ? 'Odmor ' : 'Rest ') + integer(row.restSeconds, path + '.restSeconds', 0, 86400) + ' s');
  }
  if (row.durationSeconds !== undefined) {
    details.push((bs ? 'Trajanje ' : 'Duration ') + integer(row.durationSeconds, path + '.durationSeconds', 1, 86400) + ' s');
  }
  if (row.distanceMeters !== undefined) {
    const distance = row.distanceMeters;
    if (typeof distance !== 'number' || !Number.isFinite(distance) || distance <= 0 || distance > 500000) {
      fail('distance', path + '.distanceMeters');
    }
    details.push((bs ? 'Udaljenost ' : 'Distance ') + distance + ' m');
  }
  const notes = row.notes === undefined ? '' : text(row.notes, path + '.notes', 800, true);
  const instructions = [details.join(' · '), notes].filter(Boolean).join('\n');
  return { id, title, exercise: title, ...(target ? { target } : {}), ...(instructions ? { instructions } : {}) };
}

export function workoutSteps(value: unknown, path: string, language: PlanRequest['language']): Step[] {
  if (value === undefined) return [];
  const steps = list(value, path, 40).flatMap((entry, index) => {
    const blockPath = path + '.' + index;
    const row = shape(entry, blockPath, ['title', 'instructions', 'exercises']);
    const title = text(row.title, blockPath + '.title', 120);
    const instructions = row.instructions === undefined
      ? '' : text(row.instructions, blockPath + '.instructions', 1000, true);
    const block = { id: 'block-' + index, title, ...(instructions ? { instructions } : {}) };
    if (row.exercises === undefined) return [block];
    const exercises = list(row.exercises, blockPath + '.exercises', 40).map((exercise, exerciseIndex) =>
      exerciseStep(exercise, blockPath + '.exercises.' + exerciseIndex, block.id + '-' + exerciseIndex, language));
    return [block, ...exercises];
  });
  if (steps.length > 100) fail('steps', path);
  return steps;
}

function readWorkouts(value: unknown, language: PlanRequest['language']) {
  const workouts = new Map<string, Workout>();
  list(value, 'plan.workouts', 100).forEach((entry, index) => {
    const path = 'plan.workouts.' + index;
    const row = shape(entry, path, ['key', 'title', 'category', 'activity', 'minutes', 'blocks']);
    const id = key(row.key, path + '.key');
    if (workouts.has(id)) fail('duplicate', path + '.key', id);
    const category = row.category;
    if (typeof category !== 'string' || !Object.hasOwn(exchangeCategories, category)) {
      fail('category', path + '.category', Object.keys(exchangeCategories).join(', '));
    }
    workouts.set(id, {
      title: text(row.title, path + '.title', 120),
      activity: text(row.activity, path + '.activity', 120),
      category: exchangeCategories[category as keyof typeof exchangeCategories],
      duration: integer(row.minutes, path + '.minutes', 1, 1440),
      steps: workoutSteps(row.blocks, path + '.blocks', language),
    });
  });
  return workouts;
}

function readSchedule(value: unknown, workouts: Map<string, Workout>, request: PlanRequest, calendar: ReviewCalendar, flexible: boolean) {
  const bookings = new Map<string, ReviewBooking>();
  const locations = new Set(calendar.locationIds);
  list(value, 'plan.schedule', flexible ? 300 : 100).forEach((entry, index) => {
    const path = 'plan.schedule.' + index;
    const row = shape(entry, path, ['workout', 'dates', 'time', 'place', 'priority', ...(flexible ? ['window', 'weekStart'] : [])]);
    const workoutKey = key(row.workout, path + '.workout');
    const workout = workouts.get(workoutKey);
    if (!workout) fail('workout', path + '.workout', workoutKey);
    const startTime = row.time === undefined ? undefined : time(row.time, path + '.time');
    let place: PlanRequest['places'][number] | undefined;
    if (row.place !== null && row.place !== undefined) {
      const alias = key(row.place, path + '.place');
      place = request.places.find(item => item.alias === alias);
      if (!place || !locations.has(place.id)) fail('place', path + '.place', alias);
    }
    if (!priorities.includes(row.priority as Priority)) fail('priority', path + '.priority');
    const weekly = row.weekStart !== undefined;
    if (weekly && row.dates !== undefined) fail('placement', path);
    const dates = weekly ? [row.weekStart] : list(row.dates, path + '.dates', flexible ? 300 : 14, 1);
    dates.forEach((entry, index) => {
      const day = date(entry, path + '.dates.' + index, request);
      const id = workoutKey + ':' + day;
      if (bookings.has(id)) fail('duplicateWorkout', path + '.dates.' + index, workoutKey, day);
      const limit = flexible ? 600 : maxBookings;
      if (bookings.size === limit) fail('bookings', 'plan.schedule', String(limit));
      bookings.set(id, {
        id, source: 'proposed', priority: row.priority as Priority,
        ...(place ? { placeAlias: place.alias } : {}),
        planned: {
          ...workout, timezone: request.timezone, notes: '', locationId: place?.id ?? null,
          placement: readPlacement(row, day, path, startTime),
        },
      });
    });
  });
  return bookings;
}

function applyVariations(value: unknown, bookings: Map<string, ReviewBooking>, range: DateRange) {
  if (value === undefined) return;
  list(value, 'plan.variations', 600).forEach((entry, index) => {
    const path = 'plan.variations.' + index;
    const row = shape(entry, path, ['workout', 'date', 'instruction']);
    const workout = key(row.workout, path + '.workout');
    const day = date(row.date, path + '.date', range);
    const booking = bookings.get(workout + ':' + day);
    if (!booking) fail('variation', path, workout, day);
    if (booking.planned.notes) fail('duplicate', path, workout + ' ' + day);
    booking.planned.notes = text(row.instruction, path + '.instruction', 1000);
  });
}

function readCommitments(value: unknown, request: PlanRequest) {
  const allowed = new Set(request.classes.map(item => item.alias));
  const selected = new Set<string>();
  list(value, 'plan.commitments', 100).forEach((entry, index) => {
    const path = 'plan.commitments.' + index;
    const alias = key(entry, path);
    if (!allowed.has(alias)) fail('commitment', path, alias);
    if (selected.has(alias)) fail('duplicate', path, alias);
    selected.add(alias);
  });
  return selected;
}

export function readPlacement(row: Row, day: string, path: string, startTime?: string): Prescription['placement'] {
  if (row.weekStart !== undefined) {
    const weekday = new Date(day + 'T00:00:00Z').getUTCDay();
    if (weekday !== 1 || startTime || row.window !== undefined) fail('placement', path);
    return {kind: 'week', date: day};
  }
  if (row.window !== undefined) {
    const window = shape(row.window, path + '.window', ['start', 'end']);
    const start = time(window.start, path + '.window.start');
    const end = time(window.end, path + '.window.end');
    if (startTime || start >= end) fail('placement', path);
    return {kind: 'window', date: day, start, end};
  }
  return startTime ? {kind: 'exact', date: day, time: startTime} : {kind: 'day', date: day};
}

export function readProgram(value: unknown, request: PlanRequest, calendar: ReviewCalendar, flexible = false) {
  const plan = shape(value, 'plan', [
    'title', 'goal', 'start', 'end', 'handbook', 'weeks', 'phases', 'commitments', 'workouts', 'schedule',
    'variations',
  ]);
  const {start, end} = request;
  if (plan.start !== start || plan.end !== end) fail('planRange', 'plan', start, end);
  const title = text(plan.title, 'plan.title', 120);
  const goal = text(plan.goal, 'plan.goal', 2000);
  const handbook = readHandbook(plan.handbook);
  const weeks = readWeeks(plan.weeks, request);
  const phases = readPhases(plan.phases, request);
  const commitments = readCommitments(plan.commitments, request);
  const workouts = readWorkouts(plan.workouts, request.language);
  const expanded = readSchedule(plan.schedule, workouts, request, calendar, flexible);
  applyVariations(plan.variations, expanded, request);
  const proposed = [...expanded.values()];
  const existing = calendarBookings(calendar, request);
  if (!flexible && !proposed.length && !existing.some(booking => booking.source === 'class')) fail('empty', 'plan.schedule');

  const {bookings, findings} = calendarFindings(proposed, existing, commitments, calendar, request);
  return {proposal: {title, goal, start, end, handbook, weeks, phases, bookings}, findings, commitments};
}

export function readDraft(input: string, request: PlanRequest, calendar: ReviewCalendar): DraftReview {
  try {
    const value = decode(input);
    if (value === null || typeof value !== 'object' || Array.isArray(value)) fail('object', '$');
    const header = value as Row;
    if (header.format !== draftFormat || header.version !== draftVersion) fail('format', '$');
    const envelope = shape(value, '$', ['format', 'version', 'request', 'kind', 'plan']);
    if (envelope.request !== request.id) fail('request', 'request');
    if (envelope.kind !== request.kind) fail('kind', 'kind');
    const {proposal, findings} = readProgram(envelope.plan, request, calendar);
    return {proposal, findings, document: envelope};
  } catch (error) {
    if (error instanceof InvalidDraft) return {proposal: null, findings: [error.finding]};
    throw error;
  }
}
