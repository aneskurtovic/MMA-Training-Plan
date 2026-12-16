
import type { DateRange, PlanRequest, Priority } from './contract';
import type { Draft, DraftProgram, DraftWorkout, PlanContent } from '../plans/types';
import type { Prescription } from '../training/planner';

export const intents = ['create', 'competition', 'remaining', 'week', 'continue', 'replace', 'convert'] as const;
export type Intent = typeof intents[number];
export type Competition = {
  discipline: string; date: string; dateStatus: 'estimated' | 'confirmed';
  name?: string; weightCategory?: string; format?: string; objectives?: string; notes?: string;
  weighInDate?: string; rounds?: number;
};
export type Scope = DateRange & {
  intent: Intent | 'standalone';
  timezone: string;
  planId?: string;
  baseline?: string[];
  occurrenceIds: string[];
  classChoiceIds: string[];
  competition?: Competition;
};
export type WorkspaceRequest = Omit<PlanRequest, 'kind'> & {
  kind: 'workspace';
  scope: Scope;
  targets: {alias: string; id: string; planned: Prescription; priority: Priority}[];
  options: {alias: string; id: string; planned: Prescription; priority: Priority}[];
  openDuration: boolean;
  brief: string;
  history?: Record<string, unknown>;
  source?: PlanContent;
};
export type Suggestion =
  | {scope: 'profile'; field: 'equipment.add' | 'preferredRestDay'; value: string}
  | {scope: 'temporary'; field: 'travel'; value: string; start: string; end: string};
export type Operation =
  | {id: string; op: 'replace'; targetId: string; before: Prescription; workout: DraftWorkout}
  | {id: string; op: 'remove'; targetId: string; before: Prescription}
  | {id: string; op: 'add'; workout: DraftWorkout}
  | {id: string; op: 'selectClass'; occurrenceId: string; planned: Prescription; priority: Priority};
export type WeeklyTarget = {
  weekStart: string; category: string; activity: string; count: number; priority: Priority;
  included: string[]; options: string[];
};
export type AiProgram = DraftProgram & {
  competition?: Competition;
  weeklyTargets?: WeeklyTarget[];
  restDates?: string[];
};
export type AiSelection = {
  scope: Scope;
  program?: AiProgram;
  operations: Operation[];
};
export type ExchangeDocument = Record<string, unknown>;
export type PartialReply = {
  group: string; total: number; kind: 'create' | 'revise'; parts: Record<number, ExchangeDocument>;
};
export type BookingEdit = {
  title?: string; date?: string; time?: string; minutes?: number; locationId?: string | null;
};
export type AiDraft = Draft & {
  proposal: {
    kind: 'ai-workspace';
    language: 'en' | 'bs';
    origin?: ExchangeDocument;
    document?: ExchangeDocument;
    multipart?: PartialReply;
    excluded: string[];
    edits: Record<string, BookingEdit>;
    mappings: {places: Record<string, string | null>; classes: Record<string, string | null>};
    profileDecisions: Record<string, Suggestion>;
    // Recorded only after the athlete confirms a current preview.
    approved?: AiSelection;
  };
};

export function workspaceDraft(draft: Draft): draft is AiDraft {
  return draft.proposal.kind === 'ai-workspace';
}
export function workspaceRequest(row: {id: string}): row is WorkspaceRequest {
  return 'kind' in row && row.kind === 'workspace';
}
export function exchangeKind(intent: Scope['intent']) {
  return intent === 'remaining' || intent === 'week' || intent === 'replace' ? 'revise' : 'create';
}
export function requiresHandoff(value: AiSelection) {
  return exchangeKind(value.scope.intent) === 'revise' || !!value.program?.competition
    || !!value.program?.weeklyTargets?.length || !!value.program?.restDates?.length;
}
