import type { Locale } from '../shell';
import type { LoadUnit, Log, Planner, Prescription, SetResult, Step, StepResult } from './planner';

export const trainingOutcomes = ['completed', 'partial', 'stopped-early'] as const;

export function optionalNumber(raw: FormDataEntryValue | null) {
  return raw === null || raw === '' ? null : Number(raw);
}

export function numberInRange(value: number | null, max: number) {
  return value === null || (Number.isInteger(value) && value >= 1 && value <= max);
}

export function stepExercise(model: Planner, step: Step) {
  return step.exercise ?? (model.exerciseById.has(step.id) ? step.id : step.title);
}

export function exerciseLabel(model: Planner, exercise: string, lang: Locale) {
  return model.exerciseById.get(exercise)?.[lang] ?? exercise;
}

const exerciseKey = (name: string) => name.trim().normalize('NFKC').toLowerCase();

export function exerciseChoice(model: Planner, name: string) {
  const key = exerciseKey(name);
  for (const row of model.exerciseById.values()) {
    if ([row.id, row.en, row.bs].some(value => exerciseKey(value) === key)) return row.id;
  }
  return name.trim();
}

export function measured(set: SetResult) {
  return set.reps !== undefined || set.load !== undefined;
}

export function previousResults(logs: Log[], exercise: string, exclude?: string) {
  const key = exerciseKey(exercise);
  return [...logs].reverse().sort((a, b) => b.date.localeCompare(a.date)).find(log =>
    log.id !== exclude && log.results?.some(row => exerciseKey(row.exercise) === key && row.sets.some(measured)));
}

export function parseSet(values: FormData, index: number): SetResult | null {
  const reps = optionalNumber(values.get('reps'));
  const load = optionalNumber(values.get('load'));
  const unit = values.get('unit');
  if (reps !== null && (!Number.isInteger(reps) || reps < 0 || reps > 10000)) return null;
  if (load !== null && (!Number.isFinite(load) || load < 0 || load > 100000 || (unit !== 'kg' && unit !== 'lb'))) return null;
  return { index, ...(reps === null ? {} : { reps }), ...(load === null ? {} : { load, unit: unit as LoadUnit }) };
}

export function readStepFields(model: Planner, values: FormData, fields: Step[]) {
  const steps: Step[] = [];
  for (const step of fields) {
    const title = String(values.get(step.id + '-title') ?? '').trim();
    const instructions = String(values.get(step.id + '-instructions') ?? '');
    const count = optionalNumber(values.get(step.id + '-count'));
    const target = new FormData();
    for (const field of ['reps', 'load', 'unit']) target.set(field, values.get(step.id + '-' + field) ?? '');
    const result = parseSet(target, 0);
    if (!title || title.length > 120 || !numberInRange(count, 100) || !result || (!count && measured(result))) return;
    const exercise = title === step.title && step.exercise ? step.exercise : exerciseChoice(model, title);
    const { reps, load, unit } = result;
    steps.push({
      id: step.id, title,
      ...(instructions ? { instructions } : {}),
      ...(count || step.exercise ? { exercise } : {}),
      ...(count ? { target: { count, ...(reps === undefined ? {} : { reps }), ...(load === undefined ? {} : { load, unit }) } } : {}),
    });
  }
  return steps;
}

export function logResults(rows: StepResult[] | undefined) {
  return rows?.filter(row => row.sets.length || row.exercise);
}

export function templatePrescription(plan: Prescription, category: Prescription['category'], steps: Step[]): Prescription {
  const { title, timezone, placement, duration, notes } = plan;
  return {
    title, timezone, placement, duration, notes, category,
    activity: category ?? 'other',
    ...(steps.length ? { steps: structuredClone(steps) } : {}),
  };
}
