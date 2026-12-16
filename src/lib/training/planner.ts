import type { Locale } from '../shell';

export type Planner = typeof import('../../../planner/model.js');
export type Category = 'combat-sports' | 'strength' | 'conditioning' | 'endurance'
  | 'mobility' | 'recovery' | 'sport-recreation' | 'other';
export type Activity = 'club' | 'strength' | 'conditioning' | 'recovery' | 'other';
export type Outcome = 'completed' | 'partial' | 'stopped-early' | 'skipped' | 'missed';
export type Step = { id: string; title: string };
export type Marks = { id: string; stepId: string | null; steps: { id: string; status: 'done' | 'skipped' }[] };

type Placement = { kind: 'day'; date: string } | { kind: 'exact'; date: string; time: string };

export type Prescription = {
  title: string;
  activity: string;
  category: Category | null;
  timezone: string;
  notes: string;
  duration: number | null;
  placement: Placement;
  locationId?: string | null;
  periodId?: string | null;
  exercises?: string[];
  steps?: Step[];
};

export type Occurrence = {
  id: string;
  legacy?: boolean;
  commitmentId: string | null;
  planId: string | null;
  status: 'planned' | 'skipped' | 'removed';
  original: Prescription;
  planned: Prescription;
};

export type Log = {
  id: string;
  sessionId: string | null;
  title: string;
  date: string;
  timezone: string;
  activity: Activity;
  category?: Category;
  duration: number | null;
  effort: number | null;
  notes: string;
  locationId: string | null;
  periodId: string | null;
  exercises: string[];
  outcome?: Outcome;
};

export type Snapshot = {
  revision: number;
  profile: { timezone: string } | null;
  occurrences: Occurrence[];
  logs: Log[];
  progress: Marks[];
};

export const occurrenceHash = (id: string) => '#today:' + id;
export function occurrenceFromHash(hash: string) {
  const match = /^#today:([a-zA-Z0-9][a-zA-Z0-9:_-]{0,127})$/.exec(hash);
  return match?.[1] ?? null;
}

export function localDate(timezone: string, now = new Date()) {
  const parts = new Intl.DateTimeFormat('en', {
    timeZone: timezone, year: 'numeric', month: '2-digit', day: '2-digit',
  }).formatToParts(now);
  const values = Object.fromEntries(parts.map(part => [part.type, part.value]));
  return [values.year, values.month, values.day].join('-');
}

export function displayDate(date: string, lang: Locale, options: Intl.DateTimeFormatOptions = {}) {
  return new Intl.DateTimeFormat(lang, {
    weekday: 'short', month: 'short', day: 'numeric', ...options, timeZone: 'UTC',
  }).format(new Date(date + 'T00:00:00Z'));
}

export function compareBookings(a: Occurrence, b: Occurrence) {
  const left = a.planned.placement;
  const right = b.planned.placement;
  return left.date.localeCompare(right.date)
    || (left.kind === 'exact' ? left.time : '24:00').localeCompare(right.kind === 'exact' ? right.time : '24:00')
    || a.id.localeCompare(b.id);
}

export function workoutSteps(model: Planner, item: Occurrence, lang: Locale): Step[] {
  if (item.planned.steps) return item.planned.steps;
  const repeats = new Map<string, number>();
  return (item.planned.exercises ?? []).map(id => {
    const index = repeats.get(id) ?? 0;
    repeats.set(id, index + 1);
    return { id: index ? id + ':' + index : id, title: model.exerciseById.get(id)?.[lang] ?? id };
  });
}

function legacyActivity(category: Category): Activity {
  switch (category) {
    case 'combat-sports': return 'club';
    case 'strength': return 'strength';
    case 'conditioning':
    case 'endurance': return 'conditioning';
    case 'mobility':
    case 'recovery': return 'recovery';
    default: return 'other';
  }
}

export function makeLog(id: string, sessionId: string | null, plan: Prescription): Log {
  return {
    id, sessionId, title: plan.title, date: plan.placement.date, timezone: plan.timezone,
    activity: plan.category ? legacyActivity(plan.category) : plan.activity as Activity,
    ...(plan.category ? { category: plan.category } : {}),
    duration: null, effort: null, notes: '', outcome: 'completed',
    locationId: plan.locationId ?? null, periodId: plan.periodId ?? null, exercises: [...(plan.exercises ?? [])],
  };
}
