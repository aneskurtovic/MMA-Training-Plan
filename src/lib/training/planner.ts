import type { Locale } from '../shell';
import type { Draft, SavedPlan } from '../plans/types';

export type Planner = typeof import('../../../planner/model.js');
export type Category = 'combat-sports' | 'strength' | 'conditioning' | 'endurance'
  | 'mobility' | 'recovery' | 'sport-recreation' | 'other';
export type Activity = 'club' | 'strength' | 'conditioning' | 'recovery' | 'other';
export type Outcome = 'completed' | 'partial' | 'stopped-early' | 'skipped' | 'missed';
export type Priority = 'essential' | 'recommended' | 'optional';
export type LoadUnit = 'kg' | 'lb';
export type MarkStatus = 'done' | 'skipped';
export type SetTarget = { count: number; reps?: number; load?: number; unit?: LoadUnit };
export type Step = { id: string; title: string; instructions?: string; exercise?: string; target?: SetTarget };
export type SetResult = { index: number; status?: MarkStatus; reps?: number; load?: number; unit?: LoadUnit };
export type StepResult = { id: string; exercise: string; sets: SetResult[] };
export type Marks = {
  id: string;
  stepId: string | null;
  steps: { id: string; status: MarkStatus }[];
  results?: StepResult[];
};

export type Placement = { kind: 'day'; date: string }
  | { kind: 'exact'; date: string; time: string }
  | { kind: 'window'; date: string; start: string; end: string }
  | { kind: 'week'; date: string };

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

export type Replacement = { occurrenceId: string } | { logId: string };

export type Occurrence = {
  id: string;
  legacy?: boolean;
  projected?: boolean;
  clubOptionId?: string;
  commitmentId: string | null;
  planId: string | null;
  status: 'planned' | 'skipped' | 'removed';
  priority?: Priority;
  skipReason?: string;
  replacement?: Replacement;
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
  completionMethod?: 'quick';
  results?: StepResult[];
  classDetails?: { focus?: string; rounds?: number };
};

export type Commitment = { id: string; title: string; membershipId: string | null };
export type ClubOption = {
  id: string;
  commitmentId: string;
  mode: 'fixed' | 'choice';
  prescription: Prescription;
  end: string | null;
  priority: Priority;
};
export type WorkoutTemplate = { id: string; prescription: Prescription };
export type WeekCheckIn = { id: string; difficulty: string; recovery: string; realism: string; notes: string };
export type Snapshot = {
  revision: number;
  plans: SavedPlan[];
  drafts: Draft[];
  profile: { timezone: string; units?: 'metric' | 'imperial'; memberships?: { id: string; name: string }[] } | null;
  sessions: { id: string; status: Occurrence['status']; planned: { date: string; time: string }; calendar?: Pick<Occurrence, 'planned' | 'priority' | 'skipReason' | 'replacement'> }[];
  commitments: Commitment[];
  occurrences: Occurrence[];
  progress: Marks[];
  logs: Log[];
  clubOptions: ClubOption[];
  restDays: { id: string; notes: string }[];
  templates: WorkoutTemplate[];
  weekCheckIns: WeekCheckIn[];
  weekReminder: boolean;
  dismissedWeekReminder: string | null;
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

export function localTime(timezone: string, now: Date) {
  return new Intl.DateTimeFormat('en-GB', {
    timeZone: timezone, hour: '2-digit', minute: '2-digit', hourCycle: 'h23',
  }).format(now);
}

export function displayDate(date: string, lang: Locale, options: Intl.DateTimeFormatOptions = {}) {
  return new Intl.DateTimeFormat(lang, {
    weekday: 'short', month: 'short', day: 'numeric', ...options, timeZone: 'UTC',
  }).format(new Date(date + 'T00:00:00Z'));
}

export function compareBookings(a: Occurrence, b: Occurrence) {
  const left = a.planned.placement;
  const right = b.planned.placement;
  const start = (item: Placement) => item.kind === 'exact' ? item.time : item.kind === 'window' ? item.start : '24:00';
  return left.date.localeCompare(right.date)
    || start(left).localeCompare(start(right))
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

export function makeLog(model: Planner, id: string, sessionId: string | null, plan: Prescription, actualDate = plan.placement.date): Log {
  return {
    id, sessionId, title: plan.title, date: actualDate, timezone: plan.timezone,
    activity: (plan.category ? model.legacyActivity(plan.category) : plan.activity) as Activity,
    ...(plan.category ? { category: plan.category } : {}),
    duration: null, effort: null, notes: '', outcome: 'completed',
    locationId: plan.locationId ?? null, periodId: plan.periodId ?? null, exercises: [...(plan.exercises ?? [])],
  };
}
