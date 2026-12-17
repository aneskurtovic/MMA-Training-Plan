import type { Guidance, Proposal } from '../ai/contract';
import type { Prescription, Priority } from '../training/planner';

export type DateRange = { start: string; end: string };
export type Competition = {
  discipline: string; date: string; dateStatus: 'estimated' | 'confirmed';
  name?: string; weightCategory?: string; format?: string; objectives?: string; notes?: string;
  weighInDate?: string; rounds?: number;
};
export type WeeklyTarget = {
  weekStart: string; category: string; activity: string; count: number; priority: Priority;
  included: string[]; options: string[];
};
export type PlanContent = Pick<Proposal, 'title' | 'start' | 'end'>
  & Partial<Pick<Proposal, 'goal' | 'handbook' | 'weeks' | 'phases'>> & {
    classOccurrenceIds?: string[];
    competition?: Competition;
    restDates?: string[];
    weeklyTargets?: WeeklyTarget[];
  };
export type CampReflection = { result: string; lesson: string; notes: string };
export type Suspension = { id: string; start: string; end: string | null; reason: 'pause' | 'camp-hold'; resumed?: string };
export type Disposition = 'completed' | 'stopped' | 'replaced' | 'cancelled';
export type SavedPlan = PlanContent & {
  id: string;
  status: 'active' | 'upcoming' | 'archived';
  requestId?: string;
  approvedRevision?: number;
  queued?: { warnings: string[]; replaces?: string };
  ended?: { effective: string; reason: Disposition };
  suspensions?: Suspension[];
  versions?: { id: string; effective: string; content: PlanContent; workouts?: DraftWorkout[] }[];
  continuedFrom?: string;
  reflection?: CampReflection;
};

export function campHold(plan: SavedPlan) {
  return plan.suspensions?.find(row => row.reason === 'camp-hold' && row.end === null && !row.resumed);
}

export function holdsDate(hold: Suspension, date: string) {
  return hold.start <= date && (!hold.end || date <= hold.end) && (!hold.resumed || date < hold.resumed);
}

export function planRestOn(plans: SavedPlan[], date: string) {
  return plans.find(plan => plan.status !== 'upcoming' && plan.restDates?.includes(date)
    && (!plan.ended || date < plan.ended.effective) && !plan.suspensions?.some(hold => holdsDate(hold, date))
    && !plans.some(incoming => incoming.queued?.replaces === plan.id && incoming.start <= date && !campHold(incoming)));
}

export type DraftWorkout = { id: string; priority: Priority; planned: Prescription };
export type DraftProgram = PlanContent & { workouts: DraftWorkout[] };
export type ManualProposal = DraftProgram & {
  kind: 'manual-plan';
  weeks: Guidance[];
  source?: { id: string; mode: 'revise' | 'repeat' | 'continue' };
  baseline?: string[];
};
export type Draft = { id: string; title: string; requestId: string | null; proposal: Record<string, unknown> };

export function manualProposal(draft: Draft): ManualProposal | undefined {
  return draft.requestId === null && draft.proposal.kind === 'manual-plan'
    ? draft.proposal as ManualProposal : undefined;
}
