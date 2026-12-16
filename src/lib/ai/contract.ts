import type { Locale } from '../shell';
import type { Category, Log, Occurrence, Prescription } from '../training/planner';

export const draftFormat = 'sylar-plan-draft';
export const draftVersion = 2;
export const planDays = 14;
export const priorities = ['essential', 'recommended', 'optional'] as const;
export type Priority = typeof priorities[number];
export const exchangeCategories = {
  combat: 'combat-sports', strength: 'strength', conditioning: 'conditioning',
  endurance: 'endurance', mobility: 'mobility', recovery: 'recovery',
  sport: 'sport-recreation', other: 'other',
} as const satisfies Record<string, Category>;

export type ExchangeLocale = Locale;
export type DateRange = { start: string; end: string };
export type RequestClass = {
  alias: string;
  occurrenceIds: string[];
  bookings: { date: string; time: string | null; minutes: number | null }[];
};
export type RequestPlace = { alias: string; id: string; equipment: string[] };
export type PlanRequest = DateRange & {
  id: string;
  kind: 'create';
  timezone: string;
  language: ExchangeLocale;
  classes: RequestClass[];
  places: RequestPlace[];
  context: Record<string, string>;
  busy: { date: string; time: string | null; minutes: number | null }[];
};
export type Handbook = {
  description: string;
  strategy: string;
  rationale: string;
  outcome: string;
  equipment: string[];
  considerations: string;
  progression: string;
  recovery: string;
};
export type Guidance = DateRange & { focus: string; priorities: string[] };
export type ReviewBooking = {
  id: string;
  source: 'proposed' | 'class' | 'existing';
  planned: Prescription;
  priority: Priority | null;
  placeAlias?: string;
};
export type Proposal = DateRange & {
  title: string;
  goal: string;
  handbook: Handbook;
  weeks: Guidance[];
  phases: (DateRange & { name: string })[];
  bookings: ReviewBooking[];
};
export type Finding = {
  severity: 'error' | 'warning' | 'info';
  code: string;
  path: string;
  values?: string[];
};
export type DraftReview = { proposal: Proposal | null; findings: Finding[]; document?: Record<string, unknown> };
export type ReviewCalendar = { occurrences: Occurrence[]; logs: Log[]; locationIds: string[] };

export function calendarWeeks(start: string, end: string): DateRange[] {
  const weeks: DateRange[] = [];
  const cursor = new Date(start + 'T00:00:00Z');
  for (let from = start; from <= end; from = cursor.toISOString().slice(0, 10)) {
    cursor.setUTCDate(cursor.getUTCDate() + (7 - cursor.getUTCDay()) % 7);
    const sunday = cursor.toISOString().slice(0, 10);
    weeks.push({ start: from, end: sunday < end ? sunday : end });
    if (sunday >= end) break;
    cursor.setUTCDate(cursor.getUTCDate() + 1);
  }
  return weeks;
}

export function replyExample(request: PlanRequest) {
  const bosnian = request.language === 'bs';
  const words = bosnian ? {
    title: 'Redovan trening', goal: 'Održati održiv raspored', workout: 'Trening snage',
    warmup: 'Zagrijavanje', directions: 'Pet minuta laganog kretanja.',
    focus: 'Održati ritam', priority: 'Isprobati trening',
  } : {
    title: 'Train consistently', goal: 'Build a sustainable routine', workout: 'Strength session',
    warmup: 'Warm up', directions: 'Five minutes of easy movement.',
    focus: 'Keep a steady rhythm', priority: 'Try the workout',
  };
  const first = new Date(request.start + 'T00:00:00Z');
  first.setUTCDate(first.getUTCDate() + 7);
  return {
    format: draftFormat, version: draftVersion, request: request.id, kind: request.kind,
    plan: {
      title: words.title, goal: words.goal, start: request.start, end: request.end,
      handbook: {
        description: words.goal, strategy: words.focus, rationale: words.goal,
        outcome: words.goal, equipment: [], considerations: '',
        progression: words.priority, recovery: '',
      } satisfies Handbook,
      weeks: calendarWeeks(request.start, request.end).map(week => ({
        ...week, focus: words.focus, priorities: [words.priority],
      })),
      commitments: request.classes.map(item => item.alias),
      workouts: [{
        key: 'strength-a', title: words.workout, category: 'strength', activity: words.workout,
        minutes: 30, blocks: [{ title: words.warmup, instructions: words.directions }],
      }],
      schedule: [{
        workout: 'strength-a', dates: [request.start, first.toISOString().slice(0, 10)],
        place: request.places[0]?.alias ?? null, priority: 'essential',
      }],
    },
  };
}

