import { compareBookings, localDate, type Log, type Occurrence, type Planner } from '../training/planner';
import { type DraftReview, type Finding, type PlanRequest, type Proposal } from './contract';
import { readDraft } from './reader';

export type SavedPlan = Pick<Proposal, 'title' | 'start' | 'end'>
  & Partial<Pick<Proposal, 'goal' | 'handbook' | 'weeks' | 'phases'>>
  & {
    id: string;
    status: 'active' | 'upcoming' | 'archived';
    requestId?: string;
    approvedRevision?: number;
    classOccurrenceIds?: string[];
  };

export type SavedDraft = {
  id: string;
  title: string;
  requestId: string | null;
  proposal: Record<string, unknown>;
};

export type PlanningSnapshot = {
  revision: number;
  sync?: { base: number; writeId?: string };
  profile: { timezone: string } | null;
  locations: { id: string; name: string }[];
  requests: ({ id: string } | PlanRequest)[];
  drafts: SavedDraft[];
  logs: Log[];
  occurrences: Occurrence[];
  plans: SavedPlan[];
};

export function isPlanRequest(request: PlanningSnapshot['requests'][number]): request is PlanRequest {
  return 'kind' in request && request.kind === 'create';
}

export function reviewPlan(model: Pick<Planner, 'readOccurrences' | 'shift'>, state: PlanningSnapshot, request: PlanRequest, reply: string): DraftReview {
  const review = readDraft(reply, request, {
    occurrences: model.readOccurrences(state, {
      start: request.start > '1000-01-03' ? model.shift(request.start, -2) : request.start,
      end: model.shift(request.end, 2),
    }),
    logs: state.logs,
    locationIds: state.locations.map(place => place.id),
  });
  if (!review.proposal) return review;

  const findings: Finding[] = [...review.findings];
  if (state.profile?.timezone !== request.timezone) {
    findings.push({ severity: 'error', code: 'profileZone', path: 'plan' });
  }
  if (request.end < localDate(request.timezone)) {
    findings.push({ severity: 'error', code: 'pastPlan', path: 'plan.end' });
  }
  const overlap = state.plans.find(plan => plan.status !== 'archived'
    && plan.start <= request.end && request.start <= plan.end);
  if (overlap) findings.push({ severity: 'error', code: 'planOverlap', path: 'plan', values: [overlap.title] });
  return { ...review, findings };
}

export function firstWorkout(state: PlanningSnapshot, planId: string) {
  const logged = new Set(state.logs.map(log => log.sessionId));
  return state.occurrences.filter(item => item.planId === planId && item.status === 'planned' && !logged.has(item.id))
    .sort(compareBookings)[0];
}
