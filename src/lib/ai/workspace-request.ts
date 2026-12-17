
import { draftFormat, draftVersion, exchangeCategories, priorities, replyExample, type PlanRequest } from './contract';
import { contextLabel, createRequest, type PromptChoices, type PromptSnapshot } from './prompt';
import { promptCopy } from './prompt-copy';
import { editableWorkouts, obligationState, revisionBaseline } from '../plans/lifecycle';
import { planReport } from '../plans/report';
import { campHold } from '../plans/types';
import type { Locale } from '../shell';
import type { Profile } from '../profile/model';
import { localDate, type Occurrence, type Planner, type Snapshot } from '../training/planner';
import { exchangeKind, type Competition, type Intent, type WorkspaceRequest } from './workspace-types';

export type WorkspaceSnapshot = Omit<Snapshot, 'profile'> & PromptSnapshot & {profile: Profile | null};
export const maxDays = 366;

export function availableTargets(model: Planner, state: WorkspaceSnapshot, today: string) {
  const logged = new Set([...state.logs.map(row => row.sessionId), ...state.progress.map(row => row.id),
    ...state.occurrences.flatMap(row => row.replacement && 'occurrenceId' in row.replacement ? [row.replacement.occurrenceId] : [])]);
  const independent = state.occurrences.filter(row => !row.planId && !row.commitmentId && !row.projected
    && !row.legacy && row.planned.activity !== 'club' && row.status === 'planned' && !row.replacement
    && row.planned.placement.date >= today && !logged.has(row.id));
  return [...independent, ...state.plans.filter(plan => plan.status === 'active' || plan.status === 'upcoming').flatMap(plan =>
    editableWorkouts(model, state, plan, today).filter(row => {
      const availability = obligationState(model, state, row);
      return !campHold(plan) && (availability === 'eligible' || (plan.status === 'upcoming' && availability === 'queued'));
    }))];
}

export function prepareRequest(model: Planner, state: WorkspaceSnapshot, input: {
  id: string; intent: Intent; start: string; end: string; openDuration: boolean; language: Locale;
  planId: string; targetId: string; brief: string; choices: PromptChoices; history: boolean;
  competition?: Competition;
}): WorkspaceRequest {
  const profile = state.profile;
  if (!profile) throw new Error('invalidScope');
  const today = localDate(profile.timezone);
  let {start, end, planId} = input;
  const selected = input.intent === 'replace' ? availableTargets(model, state, today).find(row => row.id === input.targetId) : undefined;
  if (input.intent === 'replace') {
    if (!selected || selected.planned.placement.kind === 'week') throw new Error('invalidScope');
    planId = selected.planId ?? '';
    start = end = selected.planned.placement.date;
  }
  if (input.intent === 'week') {
    start = model.shift(model.monday(today), 7);
    end = model.shift(start, 6);
    planId = state.plans.find(row => row.status !== 'archived' && !campHold(row) && row.start <= end && row.end >= start)?.id ?? '';
  }
  const plan = state.plans.find(row => row.id === planId);
  const postponed = input.intent === 'remaining' && plan?.competition && campHold(plan);
  if ((input.intent === 'continue' && plan?.status !== 'archived')
    || (input.intent === 'remaining' && (!plan || (plan.status !== 'active' && !(postponed && plan.status === 'upcoming'))
      || (plan.status === 'active' && start < plan.start) || (!postponed && start > plan.end)))
    || ((input.intent === 'competition' || postponed) && (!input.competition?.discipline.trim()
      || !model.isDate(input.competition.date) || input.competition.date < start || input.competition.date > end))
    || !model.isDate(start) || !model.isDate(end) || start < today || end < start
    || end > model.shift(start, maxDays - 1) || end > '9999-12-29') throw new Error('invalidScope');
  const row = createRequest(model, state, profile, input.id, start, input.language, input.choices, end);
  const scope = {start, end, timezone: row.timezone, intent: input.intent,
    ...(plan ? {planId: plan.id, baseline: revisionBaseline(state, plan)} : {}),
    ...(input.competition ? {competition: input.competition} : {}),
    occurrenceIds: [] as string[], classChoiceIds: [] as string[]};
  const targets = (selected ? [selected] : plan && (input.intent === 'remaining' || input.intent === 'week')
    ? editableWorkouts(model, state, plan, today).filter(row => model.inRange(row.planned.placement.date, start, end))
    : []).map((row, index) => ({id: row.id, alias: 'session-' + (index + 1), planned: row.planned,
      priority: row.priority ?? 'essential'}));
  const options = input.choices.classes && (input.intent === 'week' || input.intent === 'competition'
    || input.intent === 'create' || input.intent === 'remaining' || input.intent === 'continue')
    ? (model.clubChoices(state, start, end) as Occurrence[]).map((row, index) => ({
      id: row.id, alias: 'option-' + (index + 1), planned: row.planned, priority: row.priority ?? 'essential'})) : [];
  scope.occurrenceIds = targets.map(row => row.id);
  scope.classChoiceIds = options.map(row => row.id);
  const report = plan && input.history ? planReport(model, state, plan, today) : undefined;
  const training = report?.actuals ?? [];
  const measured = training.flatMap(log => log.effort === null ? [] : [log.effort]);
  const history = report && plan ? {
    start: plan.start, end: plan.end, goal: plan.goal, sessions: report.planned, plannedMinutes: report.plannedMinutes,
    completed: report.completed, partial: report.partial, missed: report.missed, recordedMinutes: report.minutes,
    datesTrained: new Set(training.map(log => log.date)).size,
    effort: measured.length ? {average: Math.round(measured.reduce((a, b) => a + b, 0) / measured.length * 10) / 10, samples: measured.length} : null,
  } : undefined;
  return {...row, kind: 'workspace', scope, targets, options, openDuration: input.openDuration,
    ...(plan && (input.intent === 'continue' || input.intent === 'remaining') ? {source: {
      title: plan.title, goal: plan.goal, start: plan.start, end: plan.end,
      ...(postponed ? { competition: plan.competition } : {}),
      phases: plan.phases, weeks: plan.weeks?.filter(week => input.intent === 'continue' || week.end >= start),
    }} : {}),
    brief: input.brief.trim(), ...(history ? {history} : {})};
}

export function workspacePrompt(request: WorkspaceRequest) {
  const {scope, language} = request;
  const bs = language === 'bs';
  const t = promptCopy[language];
  const kind = exchangeKind(scope.intent);
  const envelope = {format: draftFormat, version: draftVersion, request: request.id, kind};
  const sampleEnd = request.openDuration && request.end > request.start ? request.start : request.end;
  const sample = replyExample({...request, end: sampleEnd, kind: 'create'} as PlanRequest).plan;
  sample.schedule[0].dates = [sample.start];
  const firstDay = request.targets[0]?.planned.placement.date ?? request.start;
  const workout = {date: firstDay, title: bs ? 'Lagani trening' : 'Easy session', category: 'mobility',
    activity: bs ? 'Mobilnost' : 'Mobility', minutes: 20};
  const operation = request.targets.length && scope.intent !== 'week'
    ? {op: 'replace', target: request.targets[0].alias, ...workout}
    : {op: 'add', key: 'mobility-a', ...workout, priority: 'optional'};
  const campRevision = scope.intent === 'remaining' && scope.competition;
  const example = kind === 'create' || campRevision
    ? {...envelope, plan: {...sample, ...(scope.competition ? {competition: scope.competition} : {})}}
    : {...envelope, changes: [operation]};
  const describe = ({alias, planned, priority}: WorkspaceRequest['targets'][number], full: boolean) => ({
    alias, title: full ? planned.title : undefined, category: planned.category, placement: planned.placement,
    minutes: planned.duration, priority,
    ...(full ? {steps: planned.steps?.map(({title, exercise, target}) => ({title, exercise, target}))} : {}),
  });
  const context = {
    timezone: request.timezone, brief: request.brief,
    profile: Object.fromEntries(Object.entries(request.context).map(([key, value]) => [contextLabel(key, language), value])),
    classes: request.classes.map(({alias, bookings}) => ({alias, bookings})),
    places: request.places.map(({alias, equipment}) => ({alias, equipment})), busy: request.busy,
    targets: request.targets.map(row => describe(row, true)), options: request.options.map(row => describe(row, false)),
    competition: scope.competition, source: request.source, history: request.history,
  };
  const task = {
    create: bs ? 'Napravi cjelovit program treninga.' : 'Create a complete training program.',
    competition: bs ? 'Predloži pripreme u fazama do navedenog takmičenja. Zadrži status procjene datuma.' : 'Propose a phased camp up to the event. Preserve the supplied date status.',
    remaining: campRevision
      ? bs ? 'Predloži izmijenjene faze i treninge za odgođene pripreme. Koristi plan i novi datum takmičenja.'
        : 'Propose revised phases and workouts for the postponed camp. Use plan and the supplied new competition date.'
      : bs ? 'Revidiraj dozvoljeni ostatak programa. Pošalji changes za pojedinačne izmjene ili plan za strukturni prijedlog.'
        : 'Revise the authorized remainder. Use changes for individual operations or plan for a structural proposal.',
    week: bs ? 'Predloži treninge za sljedeću sedmicu i računaj postojeće termine.' : 'Plan next week around existing sessions and class choices.',
    continue: bs ? 'Napravi novi blok s novim datumima na osnovu prethodnog programa.' : 'Design a fresh block with new dates based on the previous program.',
    replace: bs ? 'Zamijeni samo navedeni trening. Potvrdi raspoloživo vrijeme i opremu.' : 'Replace only the supplied workout. Confirm available time and equipment.',
    convert: bs ? 'Pretvori program dogovoren u ovom razgovoru. Sačuvaj sadržaj, doziranje i fleksibilne termine. Pitaj samo za podatke koji nedostaju.' : 'Convert the program already agreed in this conversation. Preserve its content, prescriptions and flexible timing. Ask only about missing details.',
    standalone: '',
  }[scope.intent];
  const output = bs
    ? 'Nakon dogovora vrati jedan JSON objekt bez dodatnog teksta. Zadrži format, version, kind i request iz primjera. Uključi samo planirane treninge.'
    : 'After agreement return one JSON object without surrounding commentary. Keep format, version, kind and request from the example. Include planned training only.';
  const rules = kind === 'create' || scope.intent === 'remaining'
    ? t.schema(Object.keys(exchangeCategories).join(', '), priorities.join(', '), request.openDuration || scope.intent === 'remaining', true) + '\n' + (bs
      ? 'Osim time, termin može koristiti window {start,end} ili weekStart (ponedjeljak, bez dates). Svaka sedmica treba imati fokus i prioritete.'
      : 'For a flexible slot use window {start,end} instead of time, or weekStart (a Monday, with no dates or time). Include guidance for each clipped calendar week.')
    : (bs ? 'Koristi kategorije ' : 'Use categories ') + Object.keys(exchangeCategories).join(', ') + '.';
  const changeRules = scope.intent === 'replace'
    ? (bs ? 'Dozvoljen je samo jedan replace s datim target i datumom. Prioritet se nasljeđuje.' : 'Return one replace with the supplied target alias and original date. Priority is inherited.')
    : kind === 'revise' && !campRevision ? (bs
      ? 'changes koristi replace s target, add s jedinstvenim key i priority ili selectClass s option, date i priority. U preostalom periodu remove traži eksplicitni target. Izostavljeni treninzi ostaju. Samo dozvoljeni datumi i oznake.'
      : 'Use changes with replace and target, add with a unique key and priority, or selectClass with option, date and priority. For remaining training, remove requires an explicit target. Omitted sessions stay. Use only authorized dates and aliases.') : '';
  const extras = bs
    ? 'Po želji vrati suggestions: {scope:"profile",field:"equipment.add" ili "preferredRestDay",value:"…"} ili {scope:"temporary",field:"travel",value:"…",start:"YYYY-MM-DD",end:"YYYY-MM-DD"}. Za duži odgovor koristi odvojene JSON objekte s istim zaglavljem i part:{group:"draft-a",number:1,total:3}. Razdijeli nizove po cijelim stavkama. Metapodatke plana navedi jednom.'
    : 'Optional suggestions: {scope:"profile",field:"equipment.add" or "preferredRestDay",value:"…"} or {scope:"temporary",field:"travel",value:"…",start:"YYYY-MM-DD",end:"YYYY-MM-DD"}. For long replies use separate JSON objects with the same envelope and part:{group:"draft-a",number:1,total:3}. Split arrays at whole entries and include plan metadata once.';
  return [task, request.openDuration ? (bs ? 'Predloži trajanje unutar raspona ' : 'Recommend a duration within ') + request.start + ' – ' + request.end
    : request.start + ' – ' + request.end,
    JSON.stringify(context, null, 2), scope.intent === 'convert' ? '' : t.interview,
    t.strategy, output, rules, changeRules,
    bs ? 'Prioriteti su essential, recommended i optional. Samo odabrani klupski termini idu u changes. Izostavi treninge koji se ne mijenjaju.'
      : 'Priorities are essential, recommended and optional. Use only offered class aliases and include only changed sessions.',
    extras, JSON.stringify(example, null, 2)].filter(Boolean).join('\n\n');
}
