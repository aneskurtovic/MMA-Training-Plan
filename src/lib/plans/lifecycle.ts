import { warnings } from '../calendar/schedule';
import { orderedJSON } from '../../../planner/serialization.js';
import type { Occurrence, Planner, Snapshot } from '../training/planner';
import { requiresHandoff, workspaceDraft, type AiSelection, type Operation } from '../ai/workspace-types';
import { campHold, holdsDate, manualProposal, type CampReflection, type DateRange, type Disposition, type DraftWorkout,
  type ManualProposal, type PlanContent, type SavedPlan, type Suspension } from './types';

type Application = 'revise' | 'replacement' | 'new' | 'calendar';
export type Transition =
  | { kind: 'publish'; draftId: string; replaceId?: string; releaseSuspensionId?: string; application?: Application }
  | { kind: 'pause'; planId: string; start: string; end: string | null; reason?: Suspension['reason'] }
  | { kind: 'resume'; planId: string; suspensionId: string; shift?: boolean }
  | { kind: 'end'; planId: string; reason: Disposition }
  | { kind: 'confirmDate'; planId: string }
  | { kind: 'reflect'; planId: string; reflection: CampReflection }
  | { kind: 'start'; planId: string }
  | { kind: 'advance' };

export type Change = { before?: Occurrence; after?: Occurrence; returning?: boolean; classReference?: boolean };
export type PlanWarning = { key: string; title: string; date: string; other?: string; minutes?: number };
type PlanModel = Pick<Planner, 'isDate' | 'shift' | 'readOccurrences' | 'findOccurrence' | 'retainOccurrence' | 'inRange' | 'monday' | 'clubChoices'>;
const contains = (range: DateRange, date: string) => range.start <= date && date <= range.end;
const overlap = (a: DateRange, b: DateRange) => a.start <= b.end && b.start <= a.end;
const scheduled = (row: Occurrence) => row.status === 'planned';
const dateOf = (row: Pick<Occurrence, 'planned'>) => row.planned.placement.date;
const plusDays = (from: string, to: string) => Math.round((Date.parse(to) - Date.parse(from)) / 86400000);
const typeOf = (row: Pick<Occurrence, 'planned'>) => row.planned.placement.kind;

export function contentOf(plan: PlanContent): PlanContent {
  const { title, start, end, goal, handbook, phases, weeks, classOccurrenceIds, competition, restDates, weeklyTargets } = plan;
  return { title, start, end, goal, handbook, phases, weeks, classOccurrenceIds, competition, restDates, weeklyTargets };
}

function bookingDays(model: PlanModel, row: Pick<Occurrence, 'planned'>, plan?: SavedPlan): DateRange {
  const start = dateOf(row);
  if (typeOf(row) !== 'week') return { start, end: start };
  const sunday = model.shift(start, 6);
  return { start: plan && plan.start > start ? plan.start : start, end: plan && plan.end < sunday ? plan.end : sunday };
}

export function obligationState(model: PlanModel, state: Pick<Snapshot, 'plans'>, row: Occurrence) {
  if (!row.planId) return 'eligible';
  const plan = state.plans.find(item => item.id === row.planId);
  if (!plan) return 'eligible';
  const dates = bookingDays(model, row, plan);
  if (!overlap(dates, plan) || dates.start > dates.end) return 'withdrawn';
  const cutover = state.plans.find(item => item.status === 'upcoming' && item.queued?.replaces === plan.id && !campHold(item));
  if (plan.ended && plan.ended.effective <= dates.end) return 'withdrawn';
  if (cutover && cutover.start <= dates.end) return 'queued';
  const holds = plan.suspensions ?? [];
  if (holds.length && model.isDate(dates.start) && dates.start <= dates.end) {
    for (let day = dates.start; ; day = model.shift(day, 1)) {
      if (!holds.some(hold => holdsDate(hold, day))) break;
      if (day === dates.end) return 'suspended';
    }
  }
  return plan.status === 'upcoming' ? 'queued' : 'eligible';
}

export function coversPausedWeek(model: PlanModel, state: Pick<Snapshot, 'plans'>, start: string, end: string) {
  return state.plans.some(plan => plan.start <= start && plan.end >= end
    && plan.status !== 'upcoming' && (!plan.ended || plan.ended.effective > end)
    && Array.from({ length: 7 }, (_, offset) => model.shift(start, offset)).every(day =>
      plan.suspensions?.some(hold => holdsDate(hold, day))));
}

function protectedWorkouts(state: Snapshot) {
  return new Set([
    ...state.logs.map(log => log.sessionId),
    ...state.progress.map(row => row.id),
    ...state.occurrences.flatMap(row => [
      ...(row.replacement ? [row.id] : []),
      ...(row.replacement && 'occurrenceId' in row.replacement ? [row.replacement.occurrenceId] : []),
    ]),
  ]);
}

export function editableWorkouts(model: PlanModel, state: Snapshot, plan: SavedPlan, today: string) {
  const protectedIds = protectedWorkouts(state);
  return state.occurrences.filter(row => row.planId === plan.id && scheduled(row)
    && bookingDays(model, row, plan).start >= today && !protectedIds.has(row.id));
}

export function adaptationCommands(state: Snapshot, draftId: string, selection: AiSelection) {
  const { scope, program } = selection;
  const source = state.plans.find(plan => plan.id === scope.planId);
  const hold = source && campHold(source);
  const publish = (application: Application, replaceId?: string, releaseSuspensionId?: string): Transition =>
    ({ kind: 'publish', draftId, application, replaceId, releaseSuspensionId });
  if (!program) return [publish(source ? 'revise' : 'calendar')];
  if (scope.intent === 'remaining') {
    if (!source) return [];
    return hold ? [publish('revise', undefined, hold.id)]
      : [publish('revise'), publish('replacement', source.id)];
  }
  const incumbent = state.plans.find(plan => plan.status === 'active' && overlap(plan, program));
  return [incumbent ? publish('replacement', incumbent.id) : publish('new')];
}

function classChoice(model: PlanModel, state: Snapshot, id: string, date: string) {
  return model.findOccurrence(state, id) as Occurrence | undefined
    ?? (model.clubChoices(state, date, date) as Occurrence[]).find(row => row.id === id);
}

function addSelectedClass(model: PlanModel, state: Snapshot, operation: Extract<Operation, {op: 'selectClass'}>, changes: Change[]) {
  const row = classChoice(model, state, operation.occurrenceId, operation.planned.placement.date);
  if (!row?.commitmentId || row.planId || !scheduled(row) || orderedJSON(row.planned) !== orderedJSON(operation.planned)) {
    throw new Error('changed');
  }
  if (model.retainOccurrence(state, row.id)) return;
  const after = { ...row, priority: operation.priority };
  state.occurrences.push(after);
  changes.push({ after });
}

function approvalProgram(model: PlanModel, state: Snapshot, ai: AiSelection, command: Extract<Transition, {kind: 'publish'}>,
  today: string): ManualProposal | undefined {
  const { scope, program, operations } = ai;
  const source = state.plans.find(plan => plan.id === scope.planId);
  if (!adaptationCommands(state, command.draftId, ai).some(row => orderedJSON(row) === orderedJSON(command))) throw new Error('changed');
  if (scope.end < today || (scope.planId && (!source || (scope.intent !== 'continue'
    && orderedJSON(scope.baseline) !== orderedJSON(revisionBaseline(state, source)))))) throw new Error('changed');
  const includedClasses = program?.weeklyTargets?.flatMap(row => row.included) ?? [];
  const selection = operations.flatMap(row => row.op === 'selectClass' ? [row.occurrenceId] : []);
  if (command.application !== 'revise') {
    if (!program) return;
    return { ...program, kind: 'manual-plan', weeks: program.weeks ?? [],
      classOccurrenceIds: [...new Set([...(program.classOccurrenceIds ?? []), ...includedClasses])],
      ...(scope.intent === 'continue' && source ? { source: { id: source.id, mode: 'continue' } } : {}) };
  }
  if (!source || source.status === 'archived') throw new Error('changed');
  if (command.releaseSuspensionId && !program?.competition) throw new Error('competition');
  const eligible = editableWorkouts(model, state, source, today);
  const requeue = source.status === 'upcoming' && !!command.releaseSuspensionId;
  const workouts = new Map<string, DraftWorkout>(eligible.filter(row => !program || !requeue && dateOf(row) < program.start)
    .map(row => [row.id, { id: row.id, priority: row.priority ?? 'essential', planned: row.planned }]));
  for (const operation of operations) {
    if (operation.op === 'replace' || operation.op === 'remove') {
      const prior = workouts.get(operation.targetId);
      if (!prior || !scope.occurrenceIds.includes(prior.id) || orderedJSON(prior.planned) !== orderedJSON(operation.before)) {
        throw new Error('changed');
      }
      workouts.delete(prior.id);
    }
    if ('workout' in operation) workouts.set(operation.workout.id, operation.workout);
  }
  for (const row of program?.workouts ?? []) workouts.set(row.id, row);
  const beforeBoundary = <T extends DateRange>(rows: T[] = []) => !program ? rows : rows.filter(row => !requeue && row.start < program.start)
    .map(row => ({ ...row, end: row.end < program.start ? row.end : model.shift(program.start, -1) }));
  const keepClass = (id: string) => !program || ((model.findOccurrence(state, id) as Occurrence | undefined)?.planned.placement.date
    ?? id.slice(-10)) < program.start;
  const classOccurrenceIds = [...new Set([...(source.classOccurrenceIds ?? []).filter(keepClass), ...selection,
    ...(program?.classOccurrenceIds ?? []), ...includedClasses])];
  const competition = program?.competition ? { ...source.competition, ...program.competition } : source.competition;
  if (program?.competition && competition && source.competition?.date !== competition.date && !program.competition.weighInDate) {
    delete competition.weighInDate;
  }
  return {
    ...contentOf(source), ...program, kind: 'manual-plan', start: requeue && program ? program.start : source.start,
    competition,
    phases: program ? [...beforeBoundary(source.phases), ...(program.phases ?? [])] : source.phases,
    weeks: [...beforeBoundary(source.weeks), ...(program?.weeks ?? [])],
    restDates: program ? [...(source.restDates ?? []).filter(date => !requeue && date < program.start), ...(program.restDates ?? [])] : source.restDates,
    weeklyTargets: program ? [...(source.weeklyTargets ?? []).filter(row => !requeue && model.shift(row.weekStart, 6) < program.start),
      ...(program.weeklyTargets ?? [])] : source.weeklyTargets,
    classOccurrenceIds: classOccurrenceIds.length || source.classOccurrenceIds ? classOccurrenceIds : undefined,
    source: { id: source.id, mode: 'revise' }, baseline: scope.baseline, workouts: [...workouts.values()],
  };
}

export function revisionBaseline(state: Snapshot, plan: SavedPlan) {
  const { versions: _versions, ...current } = plan;
  return [orderedJSON(current), ...state.occurrences.filter(row => row.planId === plan.id)
    .sort((a, b) => a.id.localeCompare(b.id)).map(row => orderedJSON(row))];
}

function warnFor(model: PlanModel, state: Snapshot, proposals: Occurrence[], excluded: string[], classes: string[], restDates: string[] = []) {
  const findings: PlanWarning[] = [];
  const candidates = new Set(proposals.map(row => row.id));
  const rests = new Set(restDates);
  const restWarning = (row: Occurrence) => ({key: JSON.stringify(['rest', row.id, dateOf(row)]), title: row.planned.title, date: dateOf(row)});
  for (const row of proposals) {
    const date = dateOf(row);
    const result = warnings(model, state, row.planned, [...excluded, row.id], item =>
      candidates.has(item.id) || ['eligible', 'queued'].includes(obligationState(model, state, item))
        && state.plans.find(plan => plan.id === item.planId)?.status !== 'archived');
    const plannedRest = row.planned.placement.kind !== 'week'
      && (rests.has(date) || state.plans.find(plan => plan.id === row.planId)?.restDates?.includes(date));
    if (result.rest || plannedRest) findings.push(restWarning(row));
    for (const other of result.overlaps) {
      if (candidates.has(other.id) && row.id > other.id) continue;
      findings.push({ key: JSON.stringify(['overlap', row.id, other.id, date, other.overlap]), title: row.planned.title,
        date, other: other.title, minutes: other.overlap });
    }
  }
  for (const date of rests) {
    for (const row of model.readOccurrences(state, {start: date, end: date}) as Occurrence[]) {
      if (dateOf(row) === date && typeOf(row) !== 'week' && scheduled(row) && !row.replacement
        && !candidates.has(row.id) && !excluded.includes(row.id) && !state.logs.some(log => log.sessionId === row.id)
        && ['eligible', 'queued'].includes(obligationState(model, state, row))) findings.push(restWarning(row));
    }
  }
  for (const id of classes) {
    const row = model.findOccurrence(state, id) as Occurrence | undefined;
    if (!row || !scheduled(row) || (!row.commitmentId && row.planned.activity !== 'club')) {
      findings.push({ key: JSON.stringify(['class', id]), title: row?.planned.title ?? id, date: row ? dateOf(row) : id.slice(-10) });
    }
  }
  return findings;
}


function openPlanRows(state: Snapshot, planId: string, from: string, model: PlanModel) {
  const logs = new Set(state.logs.map(log => log.sessionId));
  const plan = state.plans.find(row => row.id === planId);
  return state.occurrences.filter(row => row.planId === planId && scheduled(row) && !logs.has(row.id)
    && bookingDays(model, row, plan).end >= from);
}

export function queueWarnings(model: PlanModel, state: Snapshot, plan: SavedPlan) {
  return warnFor(model, state, openPlanRows(state, plan.id, plan.start, model), [], plan.classOccurrenceIds ?? [], plan.restDates);
}

function archive(plan: SavedPlan, effective: string, reason: Disposition) {
  plan.status = 'archived';
  plan.ended = { effective, reason };
  delete plan.queued;
}

function version(plan: SavedPlan, effective: string, id: string, rows: Occurrence[]) {
  plan.versions = [...(plan.versions ?? []), { id, effective, content: contentOf(plan),
    workouts: rows.map(row => ({ id: row.id, priority: row.priority ?? 'essential', planned: row.planned })) }];
}

function closeSuspension(plan: SavedPlan, hold: Suspension, resumeDate: string, today: string, model: PlanModel) {
  if (resumeDate <= hold.start && hold.reason !== 'camp-hold') plan.suspensions = plan.suspensions?.filter(row => row !== hold);
  else {
    hold.end = resumeDate <= hold.start ? hold.start : model.shift(resumeDate, -1);
    hold.resumed = today;
  }
}

function checkDraft(model: PlanModel, proposal: ManualProposal, today: string, editing: SavedPlan | undefined) {
  if (!model.isDate(proposal.start) || !model.isDate(proposal.end) || proposal.end < today || proposal.start > proposal.end
    || (!editing && proposal.start < today) || (editing?.status === 'active' && proposal.start !== editing.start)) throw new Error('dates');
  const phases = [...(proposal.phases ?? [])].sort((a, b) => a.start.localeCompare(b.start));
  if (phases.some((phase, i) => !contains(proposal, phase.start) || !contains(proposal, phase.end)
    || (i > 0 && phases[i - 1].end >= phase.start))) throw new Error('phases');
  if (proposal.workouts.some(row => !overlap(proposal, bookingDays(model, row))
    || (row.planned.placement.kind === 'week' ? model.shift(row.planned.placement.date, 6) : row.planned.placement.date) < today)) {
    throw new Error('workoutDates');
  }
  const event = proposal.competition;
  if (event && (!model.isDate(event.date) || !contains(proposal, event.date)
    || (event.date < today && event.date !== editing?.competition?.date))) throw new Error('competition');
  if (editing?.competition && !event) throw new Error('competition');
}

// Pure preview over a snapshot. Commit only after explicit review against the same revision.
// The API runs this again with the account's local date and compare-and-swap.
export function previewTransition(model: PlanModel, state: Snapshot, transition: Transition, today: string, uid: () => string) {
  const next = structuredClone(state);
  const changes: Change[] = [];
  let findings: PlanWarning[] = [];
  let blocked: SavedPlan[] = [];
  let target: SavedPlan | undefined;
  const plan = 'planId' in transition ? next.plans.find(row => row.id === transition.planId) : undefined;

  if (transition.kind === 'publish') {
    const draft = next.drafts.find(row => row.id === transition.draftId);
    const workspace = draft && workspaceDraft(draft) ? draft : undefined;
    const ai = workspace?.proposal.approved;
    if (workspace && (workspace.proposal.appliedPlanId !== undefined || next.plans.some(row => row.id === workspace.id))) {
      return {next: state, changes, findings, blocked, target};
    }
    const handoff = ai && requiresHandoff(ai);
    if (Boolean(handoff) !== Boolean(transition.application)) throw new Error('changed');
    const proposal: ManualProposal | undefined = ai && handoff ? approvalProgram(model, state, ai, transition, today) : ai?.program
      ? { ...ai.program, kind: 'manual-plan' as const, weeks: ai.program.weeks ?? [],
        ...(ai?.scope.intent === 'continue' && ai.scope.planId ? {source: {id: ai.scope.planId, mode: 'continue'}} : {}) }
      : draft && manualProposal(draft);
    const selectedClasses = ai?.operations.filter(row => row.op === 'selectClass') ?? [];
    for (const operation of selectedClasses) addSelectedClass(model, next, operation, changes);
    if (workspace && !proposal && transition.application === 'calendar' && ai) {
      const protectedIds = protectedWorkouts(state);
      for (const operation of ai.operations) {
        if (operation.op === 'selectClass') continue;
        const prior = 'targetId' in operation ? next.occurrences.find(row => row.id === operation.targetId) : undefined;
        if ('targetId' in operation && (!prior || !scheduled(prior) || prior.planId || prior.commitmentId || prior.legacy
          || prior.planned.activity === 'club' || protectedIds.has(prior.id) || !ai.scope.occurrenceIds.includes(prior.id)
          || orderedJSON(prior.planned) !== orderedJSON(operation.before))) throw new Error('changed');
        if (operation.op === 'remove') throw new Error('changed');
        const row = operation.workout;
        const placement = row.planned.placement;
        if ((placement.kind === 'week' ? model.shift(placement.date, 6) : placement.date) < today) throw new Error('dates');
        if (!prior && next.occurrences.some(item => item.id === row.id)) throw new Error('changed');
        const after: Occurrence = prior ? { ...prior, ...row } : { ...row, original: row.planned, status: 'planned',
          commitmentId: null, planId: null };
        if (prior) next.occurrences[next.occurrences.indexOf(prior)] = after;
        else next.occurrences.push(after);
        changes.push({ before: prior, after });
      }
      workspace.proposal.appliedPlanId = null;
      findings = warnFor(model, next, changes.flatMap(row => row.after ? [row.after] : []), [], []);
      return { next, changes, findings, blocked, target };
    }
    if (!proposal) throw new Error('changed');
    const edit = proposal.source?.mode === 'revise' ? next.plans.find(row => row.id === proposal.source?.id) : undefined;
    if (proposal.source?.mode === 'revise' && (!edit || edit.status === 'archived'
      || JSON.stringify(proposal.baseline) !== JSON.stringify(revisionBaseline(state, edit)))) throw new Error('changed');
    checkDraft(model, proposal, today, edit);
    const released = edit?.suspensions?.find(hold => hold.id === transition.releaseSuspensionId);
    if (transition.releaseSuspensionId && (!edit || released?.reason !== 'camp-hold'
      || released.resumed || released.end !== null)) throw new Error('changed');
    if (edit && campHold(edit) && edit.competition && (!released || !proposal.competition || proposal.competition.date < today)) {
      throw new Error('competition');
    }
    const requeue = !!released && edit?.status === 'upcoming';
    if (requeue && proposal.start < today) throw new Error('dates');
    const outgoing = transition.replaceId ? next.plans.find(row => row.id === transition.replaceId) : undefined;
    if (transition.replaceId && (edit || outgoing?.status !== 'active' || outgoing.end < proposal.start)) throw new Error('changed');
    if (outgoing && (proposal.start < outgoing.start || next.plans.some(row => row.queued?.replaces === outgoing.id))) throw new Error('overlap');
    const incoming = edit && next.plans.find(row => row.queued?.replaces === edit.id);
    if (incoming && !(released && proposal.end < incoming.start)) {
      if (!handoff || ai.program || (!campHold(incoming) && ai.operations.some(row => {
        const old = 'targetId' in row && state.occurrences.find(item => item.id === row.targetId);
        return (old && bookingDays(model, old, edit).end >= incoming.start)
          || ('workout' in row && bookingDays(model, row.workout, edit).end >= incoming.start);
      }))) throw new Error('overlap');
    }
    const replacedByThisPlan = edit?.queued?.replaces;
    const reserved = next.plans.find(row => row.status !== 'archived' && row.id !== edit?.id && row.id !== outgoing?.id
      && row.id !== incoming?.id && row.id !== replacedByThisPlan && overlap(row, proposal));
    if (reserved) throw new Error('overlap');
    const immediate = proposal.start <= today;
    const incumbent = requeue ? next.plans.find(row => row.status === 'active') : undefined;
    const cutover = outgoing ?? (incumbent?.id === replacedByThisPlan && incumbent && incumbent.end >= proposal.start ? incumbent : undefined);
    const outgoingRows = cutover ? openPlanRows(next, cutover.id, proposal.start, model) : [];
    for (const row of outgoingRows) changes.push({ before: row });
    const content = contentOf(proposal);
    target = edit ?? { ...content, id: draft!.id, status: immediate ? 'active' : 'upcoming',
      continuedFrom: proposal.source?.id };
    if (edit) {
      if (replacedByThisPlan && !requeue) {
        const active = next.plans.find(row => row.id === replacedByThisPlan);
        if (!active || proposal.start <= active.start || proposal.start > active.end) throw new Error('overlap');
      }
      version(edit, today, uid(), openPlanRows(state, edit.id, today, model));
      Object.assign(edit, content);
      if (released) closeSuspension(edit, released, today, today, model);
      if (edit.status === 'upcoming' && immediate) {
        if (!requeue) throw new Error('dates');
        if (incumbent) {
          if (!cutover && (incumbent.end >= today || incumbent.suspensions?.some(hold => hold.end === null))) throw new Error('overlap');
          archive(incumbent, cutover ? today : model.shift(incumbent.end, 1), cutover ? 'replaced' : 'completed');
        }
        edit.status = 'active';
        delete edit.queued;
      }
    } else {
      if (next.plans.some(row => row.id === target?.id)) throw new Error('changed');
      const older = next.plans.find(row => row.status === 'active');
      if (immediate && older && older.id !== outgoing?.id) {
        if (older.end >= today || older.suspensions?.some(hold => hold.end === null)) throw new Error('overlap');
        archive(older, model.shift(older.end, 1), 'completed');
      }
      if (outgoing && immediate) archive(outgoing, proposal.start, 'replaced');
      next.plans.push(target);
    }
    const previous = state.plans.find(row => row.id === edit?.id);
    const editable = new Map(previous ? editableWorkouts(model, state, previous, today)
      .map(row => [row.id, row]) : []);
    const proposedIds = new Set(proposal.workouts.map(row => row.id));
    const existingIds = new Set(next.occurrences.map(row => row.id));
    for (const [id, row] of editable) {
      if (proposedIds.has(id)) continue;
      const stored = next.occurrences.find(item => item.id === id)!;
      stored.status = 'removed';
      changes.push({ before: row });
    }
    const candidates: Occurrence[] = changes.flatMap(row => row.after ? [row.after] : []);
    for (const row of proposal.workouts) {
      const prior = editable.get(row.id);
      if (!prior && existingIds.has(row.id)) throw new Error('changed');
      if (prior && orderedJSON([prior.planned, prior.priority ?? 'essential']) === orderedJSON([row.planned, row.priority])) continue;
      const after: Occurrence = prior ? { ...prior, ...row } : { ...row, planId: target.id, commitmentId: null,
        status: 'planned', original: row.planned };
      if (prior) next.occurrences[next.occurrences.findIndex(item => item.id === row.id)] = after;
      else next.occurrences.push(after);
      candidates.push(after);
      changes.push({ before: prior, after });
    }
    if (released) {
      const changed = new Set(candidates.map(row => row.id));
      for (const row of openPlanRows(next, target.id, today, model)) {
        if (!changed.has(row.id) && obligationState(model, state, row) === 'suspended'
          && ['eligible', 'queued'].includes(obligationState(model, next, row))) {
          candidates.push(row);
          changes.push({ after: row, returning: true });
        }
      }
    }
    for (const id of target.classOccurrenceIds ?? []) {
      const row = model.findOccurrence(next, id) as Occurrence | undefined;
      if (!row || row.planId || (!row.commitmentId && row.planned.activity !== 'club')) {
        if (!edit?.classOccurrenceIds?.includes(id)) throw new Error('changed');
        continue;
      }
      model.retainOccurrence(next, id);
      if (!previous?.classOccurrenceIds?.includes(id)) {
        if (!changes.some(change => change.after?.id === id)) changes.push({ after: row, classReference: true });
      }
    }
    const previousClasses = previous?.classOccurrenceIds ?? [];
    for (const id of previousClasses.filter(id => !target?.classOccurrenceIds?.includes(id))) {
      const row = model.findOccurrence(state, id) as Occurrence | undefined;
      if (row) changes.push({ before: row, classReference: true });
    }
    const restDates = target.status === 'upcoming' ? target.restDates
      : (target.restDates ?? []).filter(date => !previous?.restDates?.includes(date));
    const queueRows = target.status === 'upcoming' ? openPlanRows(next, target.id, target.start, model) : candidates;
    findings = warnFor(model, next, queueRows, outgoingRows.map(row => row.id), target.classOccurrenceIds ?? [], restDates);
    if (target.status === 'upcoming') target.queued = { warnings: findings.map(row => row.key),
      replaces: requeue ? cutover?.id : outgoing?.id ?? target.queued?.replaces };
    if (workspace) workspace.proposal.appliedPlanId = target.id;
    else next.drafts = next.drafts.filter(row => row.id !== draft!.id);
  } else if (transition.kind === 'pause') {
    const campPostponement = transition.reason === 'camp-hold' && !!plan?.competition;
    if (!plan || (plan.status !== 'active' && !(campPostponement && plan.status === 'upcoming'))
      || !model.isDate(transition.start) || transition.start < today
      || transition.start > plan.end || (transition.end !== null && (!model.isDate(transition.end)
        || transition.end < transition.start || transition.end > plan.end))) throw new Error('dates');
    const hold: Suspension = { id: uid(), start: transition.start, end: transition.end, reason: transition.reason ?? 'pause' };
    if (hold.reason === 'camp-hold' ? campHold(plan) : plan.suspensions?.some(row =>
      row.start <= (hold.end ?? plan.end) && holdsDate(row, row.start > hold.start ? row.start : hold.start))) throw new Error('paused');
    if (plan.competition && hold.reason === 'camp-hold' && (hold.start !== today || hold.end !== null)) throw new Error('dates');
    plan.suspensions = [...(plan.suspensions ?? []), hold];
    for (const row of openPlanRows(next, plan.id, hold.start, model)) {
      if (obligationState(model, next, row) === 'suspended') changes.push({ before: row });
    }
    if (campPostponement && plan.queued?.replaces) {
      for (const row of openPlanRows(next, plan.queued.replaces, plan.start, model)) {
        if (obligationState(model, next, row) === 'eligible') changes.push({ after: row, returning: true });
      }
    }
    target = plan;
  } else if (transition.kind === 'resume') {
    const hold = plan?.suspensions?.find(row => row.id === transition.suspensionId);
    if (!plan || plan.status !== 'active' || hold?.reason !== 'pause' || hold.resumed) throw new Error('changed');
    const resumeDate = hold.end && hold.end < today ? model.shift(hold.end, 1) : today;
    closeSuspension(plan, hold, resumeDate, today, model);
    if (transition.shift) {
      const days = plusDays(hold.start, today);
      if (days <= 0) throw new Error('dates');
      const eligible = editableWorkouts(model, next, plan, hold.start);
      const reissue = new Set(eligible.filter(row => dateOf(row) < today
        && obligationState(model, state, row) === 'suspended').map(row => row.id));
      const end = model.shift(plan.end, days);
      if (!model.isDate(end)) throw new Error('dates');
      blocked = next.plans.filter(row => row.id !== plan.id && row.status !== 'archived' && overlap(row, { start: plan.start, end }));
      version(plan, today, uid(), eligible);
      const moveRanges = <T extends DateRange>(ranges: T[] = []) => ranges.flatMap(row => row.end < hold.start ? [row]
        : [...(row.start < hold.start ? [{ ...row, end: model.shift(hold.start, -1) }] : []),
          { ...row, start: model.shift(row.start < hold.start ? hold.start : row.start, days), end: model.shift(row.end, days) }]);
      plan.end = end;
      plan.phases = moveRanges(plan.phases);
      plan.weeks = moveRanges(plan.weeks);
      const shifted = eligible.filter(row => reissue.has(row.id)
        || (dateOf(row) >= today && obligationState(model, next, row) === 'eligible')).map(row => {
        const placement = row.planned.placement;
        const date = model.shift(placement.date, days);
        const planned = { ...row.planned, placement: { ...placement, date: placement.kind === 'week' ? model.monday(date) : date } };
        const after = reissue.has(row.id)
          ? { ...row, id: row.id + ':' + hold.id, original: planned, planned }
          : { ...row, planned };
        if (reissue.has(row.id)) next.occurrences.push(after);
        else next.occurrences[next.occurrences.indexOf(row)] = after;
        changes.push({ before: row, after });
        return after;
      });
      findings = warnFor(model, next, shifted, [], []);
    } else {
      for (const row of openPlanRows(next, plan.id, today, model)) {
        if (obligationState(model, state, row) === 'suspended' && obligationState(model, next, row) === 'eligible') changes.push({ after: row });
      }
    }
    target = plan;
  } else if (transition.kind === 'confirmDate') {
    if (!plan?.competition || plan.status === 'archived' || campHold(plan) || plan.competition.dateStatus !== 'estimated'
      || plan.competition.date < today) throw new Error('competition');
    version(plan, today, uid(), []);
    plan.competition = { ...plan.competition, dateStatus: 'confirmed' };
    target = plan;
  } else if (transition.kind === 'reflect') {
    if (!plan?.competition || plan.status !== 'archived') throw new Error('competition');
    if (Object.values(transition.reflection).some(Boolean)) plan.reflection = transition.reflection;
    else delete plan.reflection;
    target = plan;
  } else if (transition.kind === 'end') {
    if (!plan || plan.status === 'archived' || (transition.reason === 'completed'
      && (plan.status !== 'active' || today < plan.end || plan.suspensions?.some(row => row.end === null)))) throw new Error('dates');
    const effective = transition.reason === 'completed' ? model.shift(plan.end, 1) : today;
    for (const row of openPlanRows(next, plan.id, effective, model)) changes.push({ before: row });
    for (const row of next.plans) if (row.queued?.replaces === plan.id) delete row.queued.replaces;
    archive(plan, effective, transition.reason);
    target = plan;
  } else {
    target = transition.kind === 'start' ? plan : next.plans.filter(row => row.status === 'upcoming' && row.start <= today && !campHold(row))
      .sort((a, b) => a.start.localeCompare(b.start))[0];
    if (!target || target.status !== 'upcoming' || target.start > today || campHold(target)) {
      if (transition.kind === 'advance') return { next: state, changes, findings };
      throw new Error('dates');
    }
    if (target.end < today) {
      if (transition.kind === 'start') throw new Error('dates');
      archive(target, target.start, 'stopped');
      return { next, target, changes, findings };
    }
    const active = next.plans.find(row => row.status === 'active');
    const replacing = active && target.queued?.replaces === active.id;
    if (active && !replacing && (active.end >= target.start || active.suspensions?.some(row => row.end === null))) throw new Error('overlap');
    const effective = target.start;
    const outgoingRows = active && replacing ? openPlanRows(next, active.id, effective, model) : [];
    const candidates = openPlanRows(next, target.id, effective, model);
    findings = warnFor(model, next, candidates, outgoingRows.map(row => row.id), target.classOccurrenceIds ?? [], target.restDates);
    if (transition.kind === 'advance' && findings.some(row => !target?.queued?.warnings.includes(row.key))) {
      return { next: state, changes, findings };
    }
    for (const row of outgoingRows) changes.push({ before: row });
    for (const row of candidates) changes.push({ after: row });
    if (active) archive(active, replacing ? effective : model.shift(active.end, 1), replacing ? 'replaced' : 'completed');
    if (today > effective) target.suspensions = [...(target.suspensions ?? []), {
      id: uid(), start: effective, end: model.shift(today, -1), reason: 'pause', resumed: today,
    }];
    target.status = 'active';
    delete target.queued;
  }
  return { next, target, changes, findings, blocked };
}

export function readTransition(value: unknown): Transition | undefined {
  if (!value || typeof value !== 'object' || !('kind' in value)) return;
  const row = value as Record<string, unknown>;
  if (row.kind === 'advance') return { kind: 'advance' };
  if (row.kind === 'publish' && typeof row.draftId === 'string'
    && (row.replaceId === undefined || typeof row.replaceId === 'string')
    && (row.releaseSuspensionId === undefined || typeof row.releaseSuspensionId === 'string')
    && (row.application === undefined || row.application === 'revise' || row.application === 'replacement'
      || row.application === 'new' || row.application === 'calendar')) {
    return { kind: row.kind, draftId: row.draftId, replaceId: row.replaceId, releaseSuspensionId: row.releaseSuspensionId,
      application: row.application };
  }
  if (typeof row.planId !== 'string') return;
  const planId = row.planId;
  if (row.kind === 'start') return { kind: row.kind, planId };
  if (row.kind === 'confirmDate') return { kind: row.kind, planId };
  if (row.kind === 'reflect' && row.reflection && typeof row.reflection === 'object') {
    const { result, lesson, notes } = row.reflection as Record<string, unknown>;
    if (typeof result === 'string' && result.length <= 1000 && typeof lesson === 'string' && lesson.length <= 1000
      && typeof notes === 'string' && notes.length <= 1000) return { kind: row.kind, planId, reflection: { result, lesson, notes } };
  }
  if (row.kind === 'end' && (row.reason === 'completed' || row.reason === 'stopped' || row.reason === 'replaced' || row.reason === 'cancelled')) {
    return { kind: row.kind, planId, reason: row.reason };
  }
  if (row.kind === 'pause' && typeof row.start === 'string' && (row.end === null || typeof row.end === 'string')
    && (row.reason === undefined || row.reason === 'pause' || row.reason === 'camp-hold')) {
    return { kind: row.kind, planId, start: row.start, end: row.end, reason: row.reason };
  }
  if (row.kind === 'resume' && typeof row.suspensionId === 'string' && (row.shift === undefined || typeof row.shift === 'boolean')) {
    return { kind: row.kind, planId, suspensionId: row.suspensionId, shift: row.shift };
  }
}
