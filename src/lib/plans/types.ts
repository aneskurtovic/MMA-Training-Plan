import type { Guidance, Proposal } from '../ai/contract';
import type { Prescription, Priority } from '../training/planner';

export type DateRange = { start: string; end: string };
export type PlanContent = Pick<Proposal, 'title' | 'start' | 'end'>
  & Partial<Pick<Proposal, 'goal' | 'handbook' | 'weeks' | 'phases'>> & {
    classOccurrenceIds?: string[];
  };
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
};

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
