import { logOutcome, trained, weeklySummary } from '../review/summary';
import type { Occurrence, Planner, Snapshot } from '../training/planner';
import type { SavedPlan } from './types';

export function planReport(model: Planner, state: Snapshot, plan: SavedPlan, today: string) {
  const classes = new Set(plan.classOccurrenceIds ?? []);
  const end = plan.ended && plan.ended.effective <= plan.end ? model.shift(plan.ended.effective, -1) : plan.end;
  const ids = new Set([...state.occurrences.filter(row => row.planId === plan.id).map(row => row.id), ...classes]);
  const weeks = new Set((model.readOccurrences(state) as Occurrence[]).filter(row => ids.has(row.id))
    .map(row => model.monday(row.planned.placement.date))
    .filter(week => week >= model.monday(plan.start) && week <= model.monday(end)));
  const rows = [...weeks].sort().flatMap(start =>
    weeklySummary(model, state, start, today).obligations.filter(row => ids.has(row.item.id)
      && (!classes.has(row.item.id) || model.inRange(row.item.planned.placement.date, plan.start, end))));
  const currentClasses = new Set(rows.filter(row => classes.has(row.item.id)).map(row => row.item.id));
  const logged = new Set(rows.flatMap(row => row.credited ? [row.credited.id] : []));
  const actuals = state.logs.filter(log => trained(log) && (logged.has(log.id)
    || (log.sessionId && (currentClasses.has(log.sessionId) || (!classes.has(log.sessionId) && ids.has(log.sessionId))))));
  const categories = new Map<string, number>();
  for (const log of actuals) {
    const key = log.category ?? log.activity;
    categories.set(key, (categories.get(key) ?? 0) + 1);
  }
  const preserved = actuals.filter(log => !logged.has(log.id));
  const preservedIds = new Set(preserved.map(log => log.sessionId));
  const preservedMinutes = state.occurrences.filter(row => preservedIds.has(row.id))
    .reduce((sum, row) => sum + (row.planned.duration ?? 0), 0);
  return {
    rows, actuals, categories, planned: rows.length + preserved.length,
    plannedMinutes: rows.reduce((sum, row) => sum + (row.item.planned.duration ?? 0), preservedMinutes),
    minutes: actuals.reduce((sum, log) => sum + (log.duration ?? 0), 0),
    completed: rows.filter(row => row.status === 'completed').length
      + preserved.filter(log => logOutcome(log) === 'completed').length,
    partial: rows.filter(row => row.status === 'partial' || row.status === 'stopped-early').length
      + preserved.filter(log => logOutcome(log) === 'partial' || logOutcome(log) === 'stopped-early').length,
    missed: rows.filter(row => row.status === 'missed').length,
    provisional: end >= plan.start && model.monday(end) >= model.monday(today),
  };
}
