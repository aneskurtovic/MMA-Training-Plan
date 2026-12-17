
import { orderedJSON } from '../../../planner/serialization.js';
import { editableWorkouts, obligationState, revisionBaseline } from '../plans/lifecycle';
import { localDate, type Occurrence, type Planner, type Prescription } from '../training/planner';
import { exchangeCategories, priorities, type Finding, type PlanRequest, type Priority } from './contract';
import { calendarBookings, calendarFindings } from './reader/calendar';
import { date, fail, integer, InvalidDraft, key, list, readPlacement, readProgram, shape, text, time, workoutSteps } from './reader';
import { exchangeHeader } from './workspace-exchange';
import { availableTargets, maxDays, type WorkspaceSnapshot } from './workspace-request';
import { exchangeKind, type AiDraft, type AiProgram, type AiSelection, type Competition,
  type Operation, type Scope, type Suggestion, type WeeklyTarget, type WorkspaceRequest } from './workspace-types';
import type { Locale } from '../shell';

type Mapping = {kind: 'places' | 'classes'; label: string; value?: string | null};
export type Review = {
  selection?: AiSelection;
  full?: AiSelection;
  suggestions: {id: string; value: Suggestion}[];
  mappings: Mapping[];
  findings: Finding[];
};
const broad = {start: '1000-01-01', end: '9999-12-29'};
const isClub = (row: Occurrence) => !!row.commitmentId || !!(row.legacy && row.planned.activity === 'club');
const minutes = (operation: Operation) => operation.op === 'selectClass' ? operation.planned.duration ?? 0
  : 'workout' in operation ? operation.workout.planned.duration ?? 0 : 0;

function priority(value: unknown, path: string): Priority {
  if (!priorities.includes(value as Priority)) fail('priority', path);
  return value as Priority;
}

function readCompetition(value: unknown, scope: Scope, bounds: {start: string; end: string}): Competition | undefined {
  if (value === undefined) {
    if (scope.competition) fail('competition', 'plan.competition');
    return;
  }
  if (exchangeKind(scope.intent) === 'revise' && !scope.competition) fail('competition', 'plan.competition');
  const path = 'plan.competition';
  const optional = ['name', 'weightCategory', 'format', 'objectives', 'notes'] as const;
  const row = shape(value, path, ['discipline', 'date', 'dateStatus', 'weighInDate', 'rounds', ...optional]);
  const discipline = text(row.discipline, path + '.discipline', 120);
  const eventDate = date(row.date, path + '.date', bounds);
  const status = row.dateStatus;
  if (status !== 'estimated' && status !== 'confirmed') fail('competition', path + '.dateStatus');
  if (scope.competition && (discipline !== scope.competition.discipline || eventDate !== scope.competition.date
    || status !== scope.competition.dateStatus)) fail('competition', path);
  const event: Competition = {discipline, date: eventDate, dateStatus: status};
  for (const field of optional) {
    if (row[field] !== undefined) event[field] = text(row[field], path + '.' + field, 1000);
  }
  if (row.weighInDate !== undefined) event.weighInDate = date(row.weighInDate, path + '.weighInDate', {...broad, end: eventDate});
  if (row.rounds !== undefined) event.rounds = integer(row.rounds, path + '.rounds', 1, 100);
  return event;
}

export function readSuggestion(value: unknown, path: string): Suggestion {
  const row = shape(value, path, ['scope', 'field', 'value', 'start', 'end']);
  if (row.scope === 'profile' && !Object.hasOwn(row, 'start') && !Object.hasOwn(row, 'end')) {
    if (row.field === 'equipment.add') return {scope: row.scope, field: row.field, value: text(row.value, path + '.value', 120)};
    if (row.field === 'preferredRestDay') {
      const value = text(row.value, path + '.value', 20).toLowerCase();
      if (!['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'].includes(value)) fail('suggestion', path);
      return {scope: row.scope, field: row.field, value};
    }
  }
  if (row.scope === 'temporary' && row.field === 'travel') {
    const start = date(row.start, path + '.start', broad);
    return {scope: row.scope, field: row.field, value: text(row.value, path + '.value', 500),
      start, end: date(row.end, path + '.end', {start, end: broad.end})};
  }
  fail('suggestion', path);
}

function applyEdit(planned: Prescription, id: string, draft: AiDraft, scope: Pick<Scope, 'start' | 'end'>, locationIds: string[], fixed = false): Prescription {
  if (!Object.hasOwn(draft.proposal.edits, id)) return planned;
  const edit = draft.proposal.edits[id];
  const path = 'edits.' + id;
  const day = edit.date === undefined ? planned.placement.date : date(edit.date, path + '.date', scope);
  if (fixed && day !== planned.placement.date) fail('scope', path);
  let placement = {...planned.placement, date: day};
  if (placement.kind === 'week' && new Date(day + 'T00:00:00Z').getUTCDay() !== 1) fail('placement', path);
  if (edit.time !== undefined) placement = edit.time ? {kind: 'exact', date: day, time: time(edit.time, path + '.time')}
    : {kind: 'day', date: day};
  if (edit.locationId && !locationIds.includes(edit.locationId)) fail('place', path, edit.locationId);
  return {...planned, placement,
    ...(edit.title === undefined ? {} : {title: text(edit.title, path + '.title', 120)}),
    ...(edit.minutes === undefined ? {} : {duration: integer(edit.minutes, path + '.minutes', 1, 1440)}),
    ...(edit.locationId === undefined ? {} : {locationId: edit.locationId})};
}

export function reviewWorkspace(model: Planner, state: WorkspaceSnapshot, draft: AiDraft, request: WorkspaceRequest | undefined,
  language: Locale): Review {
  const findings: Finding[] = [];
  const mappings: Mapping[] = [];
  const suggestions: Review['suggestions'] = [];
  const warn = (code: string, path: string, ...values: string[]) => findings.push({severity: 'warning', code, path, values});
  const info = (code: string, path: string, ...values: string[]) => findings.push({severity: 'info', code, path, values});
  let full: AiSelection | undefined;
  try {
    const document = exchangeHeader(draft.proposal.document);
    if (document.part !== undefined || document.request !== request?.id || draft.requestId !== (request?.id ?? null)
      || (request ? document.kind !== exchangeKind(request.scope.intent) : document.kind !== 'create')) fail('unknownRequest', 'request');
    const timezone = request?.timezone ?? state.profile?.timezone;
    if (!timezone || state.profile?.timezone !== timezone) fail('profileZone', 'plan');
    const today = localDate(timezone);
    const plan = document.plan === undefined ? undefined : shape(document.plan, 'plan', [
      'title', 'goal', 'start', 'end', 'handbook', 'weeks', 'phases', 'commitments', 'workouts', 'schedule',
      'variations', 'competition', 'weeklyTargets', 'restDates',
    ]);
    let bounds = request ? {start: request.start, end: request.end} : undefined;
    if (plan) {
      const start = date(plan.start, 'plan.start', {start: today, end: broad.end});
      const end = date(plan.end, 'plan.end', {start, end: model.shift(start, Math.min(maxDays - 1,
        Math.floor((Date.parse(broad.end) - Date.parse(start)) / 86400000)))});
      if (request && (start < request.start || end > request.end
        || (!request.openDuration && request.scope.intent !== 'remaining' && (start !== request.start || end !== request.end)))) fail('scope', 'plan');
      bounds = {start, end};
    }
    if (!bounds || bounds.end < today) fail('pastPlan', 'plan');
    const scope: Scope = request?.scope ?? {...bounds, timezone, intent: 'standalone', occurrenceIds: [], classChoiceIds: []};
    if ((document.kind === 'create' && (!plan || document.changes !== undefined))
      || (document.kind === 'revise' && (plan ? scope.intent !== 'remaining' || document.changes !== undefined
        : document.changes === undefined || !!scope.competition))) {
      fail('scope', 'kind');
    }
    const currentPlan = state.plans.find(row => row.id === scope.planId);
    if (scope.planId && (!currentPlan || (scope.intent === 'continue' ? currentPlan.status !== 'archived'
      : currentPlan.status === 'archived' || orderedJSON(scope.baseline) !== orderedJSON(revisionBaseline(state, currentPlan))))) fail('changedScope', 'request');
    if (document.suggestions !== undefined) {
      list(document.suggestions, 'suggestions', 30).forEach((row, index) => {
        const value = readSuggestion(row, 'suggestions.' + index);
        suggestions.push({id: index + ':' + orderedJSON(value), value});
      });
    }
    const occur = model.readOccurrences(state, {start: model.shift(bounds.start, -2), end: model.shift(bounds.end, 2)}) as Occurrence[];
    const calendar = {occurrences: occur.filter(row => !row.planId || ['eligible', 'queued'].includes(obligationState(model, state, row))
      || state.logs.some(log => log.sessionId === row.id)), logs: state.logs, locationIds: state.locations.map(row => row.id)};
    const aliases: PlanRequest = {...bounds, id: request?.id ?? draft.id, kind: 'create', language: request?.language ?? language,
      timezone, places: [...(request?.places ?? [])], classes: [...(request?.classes ?? [])], context: {}, busy: []};
    const canMap = !request || scope.intent === 'convert';
    const resolved = new Map<string, string>();
    function mapped(kind: Mapping['kind'], value: unknown, path: string) {
      const label = text(value, path, 120);
      const official = kind === 'places' ? request?.places ?? [] : request?.classes ?? [];
      if (official.some(row => row.alias === label)) return label;
      const cacheKey = kind + ':' + label;
      const cached = resolved.get(cacheKey);
      if (cached) return cached;
      if (!canMap) fail(kind === 'places' ? 'place' : 'commitment', path, label);
      const mapping = draft.proposal.mappings[kind];
      const valueId = Object.hasOwn(mapping, label) ? mapping[label] : undefined;
      if (!mappings.some(row => row.kind === kind && row.label === label)) mappings.push({kind, label, value: valueId});
      if (valueId === undefined) warn('unmapped', path, label);
      if (!valueId) return null;
      if (kind === 'places') {
        if (!calendar.locationIds.includes(valueId)) fail('place', path, label);
        const alias = 'mapped-place-' + aliases.places.length;
        aliases.places.push({alias, id: valueId, equipment: []});
        resolved.set(cacheKey, alias);
        return alias;
      }
      const item = occur.find(row => row.id === valueId && isClub(row) && row.status === 'planned'
        && model.inRange(row.planned.placement.date, bounds!.start, bounds!.end));
      if (!item) fail('commitment', path, label);
      const alias = 'mapped-class-' + aliases.classes.length;
      aliases.classes.push({alias, occurrenceIds: [item.id], bookings: [{date: item.planned.placement.date,
        minutes: item.planned.duration, time: item.planned.placement.kind === 'exact' ? item.planned.placement.time : null}]});
      resolved.set(cacheKey, alias);
      return alias;
    }
    const options = new Map((request?.options ?? []).map(row => [row.alias, row]));
    const liveChoices = new Map((model.clubChoices(state, scope.start, scope.end) as Occurrence[]).map(row => [row.id, row]));
    const workoutId = (id: string) => draft.id + ':' + id;
    let program: AiProgram | undefined;
    const operations: Operation[] = [];
    const seen = new Set<string>();
    if (plan) {
      const {competition, weeklyTargets, restDates, ...content} = plan;
      content.schedule = list(plan.schedule, 'plan.schedule', 300).map((row, index) => {
        const path = 'plan.schedule.' + index;
        const schedule = shape(row, path, ['workout', 'dates', 'time', 'window', 'weekStart', 'place', 'priority']);
        return {...schedule, place: schedule.place == null ? null : mapped('places', schedule.place, path + '.place')};
      });
      content.commitments = list(plan.commitments, 'plan.commitments', 100)
        .map((label, index) => mapped('classes', label, 'plan.commitments.' + index)).filter(Boolean);
      const result = readProgram(content, aliases, calendar, true);
      const {bookings, ...metadata} = result.proposal;
      const selectedClasses = aliases.classes.filter(row => result.commitments.has(row.alias)).flatMap(row => row.occurrenceIds)
        .filter(id => bookings.some(row => row.id === id && row.source === 'class'));
      program = {...metadata, competition: readCompetition(competition, scope, bounds),
        workouts: bookings.filter(row => row.source === 'proposed').map(row => ({
          id: workoutId(row.id), priority: row.priority!,
          planned: applyEdit(row.planned, workoutId(row.id), draft, bounds!, calendar.locationIds),
        })),
        classOccurrenceIds: [...new Set(selectedClasses)],
      };
      findings.push(...result.findings.filter(row => row.code === 'classChanged'));
      if (restDates !== undefined) program.restDates = [...new Set(list(restDates, 'plan.restDates', 366)
        .map((value, index) => date(value, 'plan.restDates.' + index, bounds!)))];
      if (weeklyTargets !== undefined) {
        program.weeklyTargets = list(weeklyTargets, 'plan.weeklyTargets', 100).map((value, index): WeeklyTarget => {
          const path = 'plan.weeklyTargets.' + index;
          const row = shape(value, path, ['weekStart', 'category', 'activity', 'count', 'priority', 'included', 'options']);
          const weekStart = date(row.weekStart, path + '.weekStart', {start: model.monday(bounds!.start), end: bounds!.end});
          if (model.monday(weekStart) !== weekStart) fail('placement', path);
          const keyOfCategory = key(row.category, path + '.category');
          if (!Object.hasOwn(exchangeCategories, keyOfCategory)) fail('category', path, Object.keys(exchangeCategories).join(', '));
          const inWeek = (day: string) => model.inRange(day, weekStart, model.shift(weekStart, 6)) && model.inRange(day, bounds!.start, bounds!.end);
          const included = list(row.included, path + '.included', 100).flatMap((value, index) => {
            const label = mapped('classes', value, path + '.included.' + index);
            return aliases.classes.find(entry => entry.alias === label)?.occurrenceIds
              .filter(id => occur.some(item => item.id === id && isClub(item) && item.status === 'planned'
                && inWeek(item.planned.placement.date))) ?? [];
          });
          const choices = list(row.options, path + '.options', 100).map(value => {
            const alias = key(value, path + '.options');
            const offered = options.get(alias);
            const live = offered && liveChoices.get(offered.id);
            if (!live || !inWeek(live.planned.placement.date)) fail('scope', path, alias);
            return live.id;
          });
          return {weekStart, activity: text(row.activity, path + '.activity', 120), category: keyOfCategory,
            count: integer(row.count, path + '.count', 1, 30), priority: priority(row.priority, path + '.priority'),
            included: [...new Set(included)], options: [...new Set(choices)]};
        });
      }
    } else {
      const eligible = new Map((scope.intent === 'replace' ? availableTargets(model, state, today) : currentPlan
        ? editableWorkouts(model, state, currentPlan, today) : []).map(row => [row.id, row]));
      for (const [index, value] of list(document.changes, 'changes', 300, 1).entries()) {
        const path = 'changes.' + index;
        const row = shape(value, path, ['op', 'target', 'key', 'option', 'date', 'time', 'window', 'weekStart',
          'place', 'title', 'category', 'activity', 'minutes', 'blocks', 'priority']);
        const {op} = row;
        if (op === 'selectClass') {
          shape(row, path, ['op', 'option', 'date', 'priority']);
          const alias = key(row.option, path + '.option');
          const day = date(row.date, path + '.date', scope);
          const offered = options.get(alias);
          const item = offered && liveChoices.get(offered.id);
          const already = offered && occur.find(entry => entry.id === offered.id && isClub(entry) && entry.status === 'planned');
          const live = item ?? already;
          if (scope.intent === 'replace' || !live || live.planned.placement.date !== day
            || orderedJSON(live.planned) !== orderedJSON(offered?.planned)) fail('scope', path);
          const id = 'class:' + live.id;
          if (seen.has(id)) fail('duplicate', path, alias);
          seen.add(id);
          operations.push({op, id, occurrenceId: live.id, planned: live.planned,
            priority: already ? already.priority ?? 'essential' : priority(row.priority, path + '.priority')});
          continue;
        }
        if (op !== 'replace' && op !== 'add' && op !== 'remove') fail('scope', path);
        if ((scope.intent === 'replace' && op !== 'replace') || (op === 'remove' && scope.intent !== 'remaining')) fail('scope', path);
        const alias = key(op === 'add' ? row.key : row.target, path + (op === 'add' ? '.key' : '.target'));
        const target = request?.targets.find(item => item.alias === alias);
        const old = target && eligible.get(target.id);
        if (op !== 'add' && (!old || orderedJSON(old.planned) !== orderedJSON(target?.planned) || !scope.occurrenceIds.includes(old.id)
          || !model.inRange(old.planned.placement.date, scope.start, scope.end))) fail('scope', path, alias);
        const id = op === 'add' ? workoutId('add:' + alias) : old!.id;
        if (seen.has(id)) fail('duplicate', path, alias);
        seen.add(id);
        if (op === 'remove') {
          shape(row, path, ['op', 'target']);
          operations.push({op, id, targetId: old!.id, before: old!.planned});
          continue;
        }
        shape(row, path, ['op', ...(op === 'add' ? ['key', 'priority'] : ['target']), 'date', 'time', 'window',
          'weekStart', 'place', 'title', 'category', 'activity', 'minutes', 'blocks']);
        if (row.weekStart !== undefined && row.date !== undefined) fail('placement', path);
        const day = date(row.weekStart ?? row.date, path + '.date', {...scope, start: today > scope.start ? today : scope.start});
        if (scope.intent === 'replace' && (day !== old?.planned.placement.date || row.weekStart !== undefined)) fail('scope', path);
        const label = row.place == null ? null : mapped('places', row.place, path + '.place');
        const category = key(row.category, path + '.category');
        if (!Object.hasOwn(exchangeCategories, category)) fail('category', path, Object.keys(exchangeCategories).join(', '));
        const planned = applyEdit({title: text(row.title, path + '.title', 120),
          category: exchangeCategories[category as keyof typeof exchangeCategories],
          activity: text(row.activity, path + '.activity', 120), duration: integer(row.minutes, path + '.minutes', 1, 1440),
          timezone, notes: '', locationId: aliases.places.find(row => row.alias === label)?.id ?? null,
          placement: readPlacement(row, day, path, row.time === undefined ? undefined : time(row.time, path + '.time')),
          steps: workoutSteps(row.blocks, path + '.blocks', aliases.language),
        }, id, draft, {...scope, start: today > scope.start ? today : scope.start}, calendar.locationIds, scope.intent === 'replace');
        const workout = {id, planned, priority: old ? old.priority ?? 'essential' : priority(row.priority, path + '.priority')};
        operations.push(old ? {op: 'replace', id, targetId: old.id, before: old.planned, workout} : {op: 'add', id, workout});
      }
    }
    full = {scope, ...(program ? {program} : {}), operations};
    const excluded = new Set(draft.proposal.excluded);
    const selectedOps = operations.filter(row => !excluded.has(row.id));
    const selectedProgram = program && {...program, workouts: program.workouts.filter(row => !excluded.has(row.id)),
      classOccurrenceIds: program.classOccurrenceIds?.filter(id => !excluded.has('class:' + id)),
      restDates: program.restDates?.filter(day => !excluded.has('rest:' + day)),
      weeklyTargets: program.weeklyTargets?.filter((_, index) => !excluded.has('target:' + index)).map(row => ({
        ...row, included: row.included.filter(id => !excluded.has('class:' + id)),
      }))};
    const proposed = [...(selectedProgram?.workouts ?? []), ...selectedOps.flatMap(row => 'workout' in row ? [row.workout] : []),
      ...selectedOps.flatMap(row => row.op === 'selectClass' && !occur.some(item => item.id === row.occurrenceId)
        ? [{id: row.id, planned: row.planned, priority: row.priority}] : [])];
    const replaced = new Set(selectedOps.flatMap(row => 'targetId' in row ? [row.targetId] : []));
    const comparison = {...calendar, occurrences: calendar.occurrences.filter(row => !replaced.has(row.id))};
    const live = calendarBookings(comparison, aliases);
    findings.push(...calendarFindings(proposed.map(row => ({...row, source: 'proposed'})), live, new Set(), comparison, aliases).findings);
    const restDays = new Set(state.restDays.map(row => row.id));
    for (const row of proposed) {
      if (row.planned.placement.kind !== 'week' && restDays.has(row.planned.placement.date)) {
        warn('restConflict', 'schedule', row.planned.title, row.planned.placement.date);
      }
    }
    const delta = selectedOps.reduce((sum, row) => sum + minutes(row) - ('before' in row ? row.before.duration ?? 0 : 0), 0);
    if (delta) info('timeChange', 'changes', String(delta));
    const existingEquipment = state.profile?.questionnaire?.equipment?.toLowerCase() ?? '';
    for (const {value} of suggestions) {
      if (value.field === 'equipment.add' && !existingEquipment.includes(value.value.toLowerCase())
        && selectedProgram?.handbook?.equipment.some(name => name.toLowerCase() === value.value.toLowerCase())) {
        warn('equipmentPending', 'plan.handbook.equipment', value.value);
      }
    }
    if (!proposed.length && !selectedOps.length && !selectedProgram?.classOccurrenceIds?.length && !selectedProgram?.weeklyTargets?.length) {
      fail('empty', 'schedule');
    }
    return {full, selection: {scope, ...(selectedProgram ? {program: selectedProgram} : {}), operations: selectedOps},
      suggestions, mappings, findings};
  } catch (error) {
    if (error instanceof InvalidDraft) return {full, suggestions, mappings, findings: [...findings, error.finding]};
    throw error;
  }
}
