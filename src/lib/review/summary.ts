import type { Log, Occurrence, Outcome, Planner, Snapshot } from '../training/planner';
import { coversPausedWeek, obligationState } from '../plans/lifecycle';
import { campHold, planRestOn } from '../plans/types';

const scores: Record<Outcome, number> = {
  completed: 1, partial: 0.5, 'stopped-early': 0.5, skipped: 0, missed: 0,
};

export const logOutcome = (log: Log) => log.outcome ?? 'completed';
export const trained = (log: Log) => scores[logOutcome(log)] > 0;
export const priorityOf = (item: Occurrence) => item.priority
  ?? (item.commitmentId || item.planId || (item.legacy && item.planned.activity === 'club') ? 'essential' : 'unassigned');

export function weeklySummary(model: Planner, state: Snapshot, start: string, today: string) {
  const end = model.shift(start, 6);
  const currentWeek = model.monday(today);
  const closed = start < currentWeek;
  const all = model.readOccurrences(state, { start, end }) as Occurrence[];
  const scheduled = all.filter(item => item.status !== 'removed'
    && model.inRange(item.planned.placement.date, start, end));
  const logsById = new Map(state.logs.map(log => [log.id, log]));
  const logsBySession = new Map(state.logs.flatMap(log => log.sessionId ? [[log.sessionId, log] as const] : []));
  const linkedReplacements = new Map(all.flatMap(item => {
    const replacement = item.replacement;
    if (!replacement || item.status !== 'planned' || logsBySession.has(item.id) || obligationState(model, state, item) !== 'eligible') return [];
    const actual = 'logId' in replacement ? logsById.get(replacement.logId) : logsBySession.get(replacement.occurrenceId);
    return [[item.id, { actual, source: 'occurrenceId' in replacement ? replacement.occurrenceId : actual?.sessionId }] as const];
  }));
  const transferred = new Set([...linkedReplacements.values()].map(row => row.source).filter(Boolean));
  const obligations = scheduled.filter(item => !transferred.has(item.id) && obligationState(model, state, item) === 'eligible').map(item => {
    const priority = priorityOf(item);
    const own = logsBySession.get(item.id);
    const replacement = linkedReplacements.get(item.id)?.actual;
    const credited = own ?? (replacement && trained(replacement) ? replacement : undefined);
    const automatic = closed && !credited && item.status === 'planned'
      && (priority === 'essential' || priority === 'recommended');
    const status: Outcome | 'pending' = credited ? logOutcome(credited) : item.status === 'skipped' ? 'skipped' : automatic ? 'missed' : 'pending';
    return { item, priority, status, automatic, credited };
  });
  const essential = obligations.filter(row => row.priority === 'essential');
  const counts = (rows: typeof obligations) => ({
    completed: rows.filter(row => row.status === 'completed').length,
    partial: rows.filter(row => row.status === 'partial').length,
    stopped: rows.filter(row => row.status === 'stopped-early').length,
    skipped: rows.filter(row => row.status === 'skipped').length,
    missed: rows.filter(row => row.status === 'missed').length,
    pending: rows.filter(row => row.status === 'pending').length,
  });
  const score = closed && essential.length
    ? essential.reduce((sum, row) => sum + (row.status === 'pending' ? 0 : scores[row.status]), 0) / essential.length
    : null;
  const logs = state.logs.filter(log => model.inRange(log.date, start, end));
  const actuals = logs.filter(trained);
  const timed = actuals.filter(log => log.duration !== null);
  const measured = timed.filter(log => log.effort !== null);
  const categories = new Map<string, number>();
  for (const log of actuals) {
    const category = log.category ?? log.activity;
    categories.set(category, 1 + (categories.get(category) ?? 0));
  }
  const creditInWeek = new Set(obligations.map(row => row.credited?.id));
  const scheduleInWeek = new Set(scheduled.map(item => item.id));
  return {
    closed, scheduled, obligations, logs, actuals, timed: timed.length, measured: measured.length, categories,
    minutes: timed.reduce((sum, log) => sum + log.duration!, 0),
    load: measured.reduce((sum, log) => sum + log.duration! * log.effort!, 0),
    extras: actuals.filter(log => !creditInWeek.has(log.id) && (!log.sessionId || !scheduleInWeek.has(log.sessionId))).length,
    restDays: state.restDays.filter(row => model.inRange(row.id, start, end)),
    misses: obligations.filter(row => row.automatic),
    essential: essential.length, score, essentialCounts: counts(essential), counts: counts(obligations),
    recommended: obligations.filter(row => row.priority === 'recommended').length,
  };
}

export function isEmptyWeek(model: Planner, state: Snapshot, start: string) {
  const end = model.shift(start, 6);
  return !coversPausedWeek(model, state, start, end)
    && !(model.readOccurrences(state, { start, end }) as Occurrence[]).some(row => row.status !== 'removed'
    && obligationState(model, state, row) !== 'withdrawn'
    && model.inRange(row.planned.placement.date, start, end))
    && !state.restDays.some(day => model.inRange(day.id, start, end))
    && !model.range(start, end).some(date => planRestOn(state.plans, date))
    && !state.plans.some(plan => plan.status !== 'archived' && !campHold(plan)
      && (plan.weeklyTargets?.some(target => target.weekStart === start && target.count > 0)
        || plan.status === 'upcoming' && plan.restDates?.some(date => model.inRange(date, start, end))))
    && !state.logs.some(log => model.inRange(log.date, start, end));
}
