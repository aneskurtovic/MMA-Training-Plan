<script lang="ts">
  import { obligationState } from '../plans/lifecycle';
  import { campCopy } from '../plans/camp-copy';
  import { campHold } from '../plans/types';
  import { onMount, tick } from 'svelte';
  import type { Locale } from '../shell';
  import { copy } from './copy';
  import SetRow from './SetRow.svelte';
  import StepEditor from './StepEditor.svelte';
  import {
    exerciseChoice, exerciseLabel, logResults, measured, numberInRange, optionalNumber, readStepFields,
    previousResults, stepExercise, templatePrescription, trainingOutcomes,
  } from './workout';
  import {
    compareBookings, displayDate, localDate, localTime, makeLog, occurrenceFromHash, occurrenceHash, workoutSteps,
    type Category, type LoadUnit, type Log, type Marks, type MarkStatus, type Occurrence, type Outcome, type Planner,
    type Prescription, type SetResult, type Snapshot, type Step, type WorkoutTemplate,
  } from './planner';

  type AddMode = 'now' | 'later' | 'past';
  type Failure = 'changed' | 'invalidDate' | 'invalidSteps' | 'invalidTitle' | 'invalidNumber' | 'invalidTemplate' | 'saveError';
  type Notice = 'complete' | 'undone' | 'saved' | 'savedWorkout' | 'templateSaved';
  let { model, lang }: { model: Planner; lang: Locale } = $props();
  let snapshot = $state.raw<Snapshot>();
  let clock = $state(new Date());
  let selectedId = $state<string | null>(null);
  let adding = $state(false);
  let mode = $state<AddMode>('now');
  let editLog = $state.raw<Log>();
  let finishingId = $state<string>();
  let quickLogId = $state<string>();
  let templatesOpen = $state(false);
  let templateEdit = $state.raw<{ source: WorkoutTemplate; id: string; duplicate: boolean }>();
  let templateForAdd = $state.raw<WorkoutTemplate>();
  let draftSteps = $state<Step[]>([]);
  let templateSteps = $state<Step[]>([]);
  let busy = $state(false);
  let loadError = $state(false);
  let failure = $state<Failure>();
  let notice = $state<Notice>();
  let heading = $state<HTMLHeadingElement>();
  let pendingAddId: string | undefined;

  const t = $derived(copy[lang]);
  const timezone = $derived(snapshot?.profile?.timezone ?? model.timezone);
  const date = $derived(localDate(timezone, clock));
  const camp = $derived(campCopy[lang]);
  const activeCamp = $derived(snapshot?.plans.find(plan => plan.status === 'active' && plan.competition
    && (plan.end >= date || campHold(plan))));
  const postponed = $derived(activeCamp && campHold(activeCamp));
  const campPhase = $derived(activeCamp?.phases?.find(phase => model.inRange(date, phase.start, phase.end)));
  const campWeek = $derived(activeCamp?.weeks?.find(week => model.inRange(date, week.start, week.end)));
  const monday = $derived(model.monday(date));
  const sunday = $derived(model.shift(monday, 6));
  const unit = $derived<LoadUnit>(snapshot?.profile?.units === 'imperial' ? 'lb' : 'kg');
  const occurrences = $derived(snapshot ? (model.readOccurrences(snapshot, { start: monday, end: model.shift(sunday, 35) }) as Occurrence[])
    .filter(item => item.status !== 'removed' && obligationState(model, snapshot!, item) === 'eligible') : []);
  const linked = $derived(new Map(snapshot?.logs.flatMap(log => log.sessionId ? [[log.sessionId, log] as const] : [])));
  const inProgress = $derived(new Map(snapshot?.progress.map(item => [item.id, item])));
  const booked = $derived(occurrences.filter(item => item.status === 'planned' && !item.replacement && !linked.has(item.id)).sort(compareBookings));
  const todays = $derived(booked.filter(item => item.planned.placement.kind !== 'week' && item.planned.placement.date === date));
  const upcoming = $derived(booked.filter(item => item.planned.placement.date > date));
  const flexible = $derived(booked.filter(item => item.planned.placement.kind === 'week' && item.planned.placement.date === monday));
  const next = $derived(todays[0]);
  const laterToday = $derived(todays.slice(1));
  const hasTodayBookings = $derived(occurrences.some(item => item.planned.placement.kind !== 'week' && item.planned.placement.date === date));
  const unfinished = $derived(booked.filter(item => {
    const placement = item.planned.placement;
    return (placement.kind === 'week' ? placement.date < monday : placement.date < date) && inProgress.has(item.id);
  }).reverse());
  const recent = $derived([...(snapshot?.logs ?? [])].reverse().sort((a, b) => b.date.localeCompare(a.date)).slice(0, 8));
  const thisWeek = $derived(occurrences.filter(item => !item.replacement && model.inRange(item.planned.placement.date, monday, sunday)));
  const completed = $derived(thisWeek.filter(item => linked.has(item.id) && outcome(linked.get(item.id)!) === 'completed').length);
  const selected = $derived(snapshot && selectedId ? model.findOccurrence(snapshot, selectedId) as Occurrence | undefined : undefined);
  const selectedLog = $derived(selectedId ? linked.get(selectedId) : undefined);
  const marks = $derived(selectedId ? inProgress.get(selectedId) : undefined);
  const steps = $derived(selected ? workoutSteps(model, selected, lang) : []);
  const resultRows = $derived(new Map((selectedLog?.results ?? marks?.results)?.map(row => [row.id, row])));
  const stepMarks = $derived(new Map(marks?.steps.map(step => [step.id, step.status])));
  const activeStep = $derived(steps.find(step => step.id === marks?.stepId)
    ?? steps.find(step => !stepMarks.has(step.id)) ?? steps[0]);
  const stepsComplete = $derived(steps.filter(step => stepStatus(step) === 'done').length);
  const finishing = $derived(finishingId && selected?.id === finishingId ? selected : undefined);
  const quickLog = $derived(snapshot?.logs.find(log => log.id === quickLogId));

  function outcome(log: Log) {
    return log.outcome ?? 'completed';
  }

  function stepStatus(step: Step) {
    const explicit = stepMarks.get(step.id);
    const done = resultRows.get(step.id)?.sets.filter(set => set.status === 'done').length;
    return explicit ?? (step.target && done === step.target.count ? 'done' : undefined);
  }

  function canComplete(item: Occurrence, current = snapshot) {
    return current && obligationState(model, current, item) === 'eligible' && item.status === 'planned' && !item.replacement
      && item.planned.placement.date <= localDate(item.planned.timezone, clock);
  }

  function actualDate(item: Occurrence) {
    return item.planned.placement.kind === 'week' ? localDate(item.planned.timezone) : item.planned.placement.date;
  }

  function categoryLabel(plan: Prescription) {
    const category = plan.category ?? plan.activity;
    return Object.hasOwn(t.category, category) ? t.category[category as keyof typeof t.category] : plan.activity;
  }

  function bookingDetails(plan: Prescription) {
    const { placement } = plan;
    const dateLabel = placement.kind === 'week' || placement.date === date ? '' : displayDate(placement.date, lang);
    const time = placement.kind === 'exact' ? placement.time : placement.kind === 'window' ? placement.start + '–' + placement.end
      : placement.kind !== 'week' ? t.allDay : placement.date === monday ? t.flexible : t.flexiblePrev + ' ' + displayDate(placement.date, lang);
    return [dateLabel, time, plan.duration === null ? '' : t.plannedTime(plan.duration)].filter(Boolean).join(' · ');
  }

  function acceptSnapshot(data: Snapshot) {
    if (!snapshot || data.revision >= snapshot.revision) snapshot = data;
    loadError = false;
  }

  async function refresh() {
    try {
      acceptSnapshot(await model.load() as Snapshot);
    } catch {
      loadError = true;
    }
  }

  async function focusHeading() {
    await tick();
    heading?.focus();
  }

  onMount(() => {
    function route() {
      const hash = window.location.hash;
      if (hash !== '' && hash !== '#today' && !hash.startsWith('#today:')) return;
      const id = occurrenceFromHash(hash);
      if (id !== selectedId) {
        selectedId = id;
        editLog = undefined;
        finishingId = undefined;
        if (id) {
          adding = false;
          templatesOpen = false;
          templateEdit = undefined;
        }
        void focusHeading();
      }
    }

    function wake() {
      clock = new Date();
      void refresh();
    }

    route();
    wake();
    const timer = window.setInterval(() => { clock = new Date(); }, 30000);
    const events = ['focus', 'sylar:cloud-change', 'sylar:local-change'];
    for (const event of events) window.addEventListener(event, wake);
    window.addEventListener('hashchange', route);
    return () => {
      window.clearInterval(timer);
      for (const event of events) window.removeEventListener(event, wake);
      window.removeEventListener('hashchange', route);
    };
  });

  async function mutate(apply: (next: Snapshot) => boolean) {
    if (busy) return false;
    busy = true;
    failure = undefined;
    notice = undefined;
    quickLogId = undefined;
    try {
      for (let attempt = 0; attempt < 3; attempt++) {
        const current = await model.load() as Snapshot;
        acceptSnapshot(current);
        const next = structuredClone(current);
        if (!apply(next)) return true;
        try {
          const saved = await model.commit(next, current.revision) as Snapshot;
          acceptSnapshot(saved);
          window.dispatchEvent(new Event('sylar:local-change'));
          return true;
        } catch (error) {
          if (!(error instanceof Error) || error.message !== 'stale') throw error;
        }
      }
      throw new Error('changed');
    } catch (error) {
      const message = error instanceof Error ? error.message : '';
      failure = message === 'changed' || message === 'invalidDate' ? message : 'saveError';
      return false;
    } finally {
      busy = false;
    }
  }

  function closePanel() {
    adding = false;
    editLog = undefined;
    finishingId = undefined;
    templatesOpen = false;
    templateEdit = undefined;
    failure = undefined;
    if (selectedId) window.location.hash = '#today';
    else void focusHeading();
  }

  function openAdd(template?: WorkoutTemplate) {
    failure = undefined;
    notice = undefined;
    quickLogId = undefined;
    mode = 'now';
    pendingAddId = undefined;
    editLog = undefined;
    templatesOpen = false;
    templateEdit = undefined;
    templateForAdd = template;
    draftSteps = structuredClone(template?.prescription.steps ?? []);
    adding = true;
    void focusHeading();
  }

  function openLog(log: Log) {
    failure = undefined;
    notice = undefined;
    quickLogId = undefined;
    editLog = log;
    void focusHeading();
  }

  async function updateProgress(itemId: string, stepId: string, edit: (progress: Marks, step: Step) => boolean) {
    return mutate(next => {
      const item = model.retainOccurrence(next, itemId) as Occurrence | undefined;
      const step = item && workoutSteps(model, item, lang).find(row => row.id === stepId);
      if (!item || !step || !canComplete(item, next) || next.logs.some(log => log.sessionId === itemId)) throw new Error('changed');
      const index = next.progress.findIndex(row => row.id === itemId);
      const prior = next.progress[index];
      const updated: Marks = prior ? { ...prior, stepId } : { id: itemId, stepId, steps: [] };
      const changed = edit(updated, step);
      if (!changed && prior?.stepId === stepId) return false;
      if (index < 0) next.progress.push(updated);
      else next.progress[index] = updated;
      return true;
    });
  }

  async function updateStep(itemId: string, stepId: string, change?: MarkStatus | 'clear') {
    await updateProgress(itemId, stepId, progress => {
      if (!change) return false;
      progress.steps = progress.steps.filter(step => step.id !== stepId);
      if (change !== 'clear') progress.steps.push({ id: stepId, status: change });
      return true;
    });
  }

  async function updateSet(itemId: string, stepId: string, index: number, edit: (before: SetResult) => SetResult) {
    return updateProgress(itemId, stepId, (progress, step) => {
      if (index < 0 || index >= (step.target?.count ?? 1)) throw new Error('changed');
      const previous = progress.results?.find(row => row.id === stepId);
      const before = previous?.sets.find(set => set.index === index) ?? { index };
      const after = edit(before);
      const sets = (previous?.sets ?? []).filter(set => set.index !== index);
      if (after.status || measured(after)) sets.push(after);
      sets.sort((a, b) => a.index - b.index);
      const exercise = previous?.exercise ?? stepExercise(model, step);
      progress.results = [...(progress.results ?? []).filter(row => row.id !== stepId), { id: stepId, exercise, sets }];
      return true;
    });
  }

  async function changeExercise(event: SubmitEvent, stepId: string) {
    event.preventDefault();
    if (!selectedId) return;
    const form = event.currentTarget as HTMLFormElement;
    const values = new FormData(form);
    const action = (event.submitter as HTMLButtonElement | null)?.value;
    const written = await updateProgress(selectedId, stepId, (progress, step) => {
      const name = String(values.get('exercise') ?? '').trim();
      if (action !== 'reset' && (!name || name.length > 120)) throw new Error('changed');
      const original = stepExercise(model, step);
      const exercise = action === 'reset' ? original : exerciseChoice(model, name);
      const prior = progress.results?.find(row => row.id === stepId);
      if (exercise === (prior?.exercise ?? original)) return false;
      progress.results = (progress.results ?? []).filter(row => row.id !== stepId);
      if (exercise !== original) progress.results.push({ id: stepId, exercise, sets: [] });
      progress.steps = progress.steps.filter(row => row.id !== stepId);
      return true;
    });
    const details = form.closest('details');
    if (written && details) details.open = false;
  }

  function saveFinish(event: SubmitEvent) {
    event.preventDefault();
    if (!finishingId) return;
    const values = new FormData(event.currentTarget as HTMLFormElement);
    const fields = readLogFields(values);
    if (fields) void complete(finishingId, fields, String(values.get('date') ?? ''));
  }

  function readLogFields(values: FormData) {
    const duration = optionalNumber(values.get('duration'));
    const effort = optionalNumber(values.get('effort'));
    const rounds = optionalNumber(values.get('rounds'));
    const notes = String(values.get('notes') ?? '');
    const focus = String(values.get('focus') ?? '').trim();
    const result = String(values.get('outcome')) as Outcome;
    if (!numberInRange(duration, 1440) || !numberInRange(effort, 10) || !numberInRange(rounds, 1000)
      || !model.outcomes.includes(result)) {
      failure = 'invalidNumber';
      return;
    }
    const classDetails = focus || rounds !== null ? { ...(focus ? { focus } : {}), ...(rounds !== null ? { rounds } : {}) } : undefined;
    return { duration, effort, notes, outcome: result, classDetails };
  }

  async function complete(itemId: string, details?: NonNullable<ReturnType<typeof readLogFields>>, loggedDate?: string) {
    const id = model.uid();
    let savedId: string = id;
    const written = await mutate(next => {
      const item = model.retainOccurrence(next, itemId) as Occurrence | undefined;
      if (!item || !canComplete(item, next)) throw new Error('changed');
      const existing = next.logs.find(log => log.sessionId === itemId);
      if (existing) {
        if (details || outcome(existing) !== 'completed') throw new Error('changed');
        savedId = existing.id;
        return false;
      }
      const actual = loggedDate ?? actualDate(item);
      if (!model.isDate(actual) || actual > localDate(item.planned.timezone)) throw new Error('invalidDate');
      const results = logResults(next.progress.find(row => row.id === itemId)?.results);
      next.logs.push({
        ...makeLog(model, id, itemId, item.planned, actual),
        ...(details ?? { completionMethod: 'quick' }),
        ...(results?.length ? { results } : {}),
      });
      return true;
    });
    if (written) {
      finishingId = undefined;
      notice = details ? 'savedWorkout' : 'complete';
      if (!details) quickLogId = savedId;
      if (selectedId) window.location.hash = '#today';
    }
  }

  async function undo(log: Log) {
    if (!log.sessionId || log.completionMethod !== 'quick') return;
    const removed = await mutate(next => {
      const current = next.logs.find(row => row.id === log.id);
      if (!current) return false;
      if (JSON.stringify(current) !== JSON.stringify(log) || current.completionMethod !== 'quick') throw new Error('changed');
      const restoreLink = (row?: Pick<Occurrence, 'replacement'>) => {
        if (row && row.replacement && 'logId' in row.replacement && row.replacement.logId === log.id && log.sessionId) {
          row.replacement = { occurrenceId: log.sessionId };
        }
      };
      for (const row of next.occurrences) restoreLink(row);
      for (const row of next.sessions) restoreLink(row.calendar);
      next.logs = next.logs.filter(row => row.id !== log.id);
      return true;
    });
    if (removed) notice = 'undone';
  }

  function choiceSteps(values: FormData) {
    if (mode === 'past') return [];
    if (templateForAdd) return structuredClone(templateForAdd.prescription.steps ?? []);
    return readStepFields(model, values, draftSteps);
  }

  async function addTraining(event: SubmitEvent) {
    event.preventDefault();
    const values = new FormData(event.currentTarget as HTMLFormElement);
    const title = String(values.get('title') ?? '').trim();
    const category = String(values.get('category')) as Category;
    const now = new Date();
    const currentDate = localDate(timezone, now);
    const scheduleDate = mode === 'now' ? currentDate : String(values.get('date'));
    const time = mode === 'now' ? localTime(timezone, now) : String(values.get('time') ?? '');
    const duration = optionalNumber(values.get('duration'));
    const effort = optionalNumber(values.get('effort'));
    const notes = String(values.get('notes') ?? '');
    const lines = String(values.get('steps') ?? '').split(/\r?\n/).map(line => line.trim()).filter(Boolean);
    if (!title || title.length > 120) { failure = 'invalidTitle'; return; }
    if (!model.isDate(scheduleDate) || (mode === 'past' ? scheduleDate > currentDate : scheduleDate < currentDate)) {
      failure = 'invalidDate';
      return;
    }
    const structured = choiceSteps(values);
    if (!structured || lines.length + structured.length > 100 || lines.some(line => line.length > 120)) {
      failure = 'invalidSteps';
      return;
    }
    if (!numberInRange(duration, 1440) || !numberInRange(effort, 10)) { failure = 'invalidNumber'; return; }

    const id = pendingAddId ??= model.uid();
    const choice = mode;
    const steps = [...structured, ...lines.map((title, index) => ({ id: 'step-' + (index + 1), title }))];
    const planned: Prescription = {
      title, activity: category, category, timezone, notes: choice === 'past' ? '' : notes,
      duration: choice === 'past' ? null : duration,
      placement: time ? { kind: 'exact', date: scheduleDate, time } : { kind: 'day', date: scheduleDate },
      ...(steps.length ? { steps } : {}),
    };
    const written = await mutate(next => {
      if (choice === 'past') {
        if (next.logs.some(log => log.id === id)) return false;
        next.logs.push({ ...makeLog(model, id, null, planned), duration, effort, notes });
      } else {
        if (model.findOccurrence(next, id)) return false;
        next.occurrences.push({ id, original: planned, planned, status: 'planned', planId: null, commitmentId: null });
      }
      return true;
    });
    if (written) {
      pendingAddId = undefined;
      adding = false;
      if (choice === 'now') window.location.hash = occurrenceHash(id);
      else {
        notice = 'saved';
        void focusHeading();
      }
    }
  }

  async function saveDetails(event: SubmitEvent) {
    event.preventDefault();
    const baseline = editLog;
    if (!baseline) return;
    const changes = readLogFields(new FormData(event.currentTarget as HTMLFormElement));
    if (!changes) return;
    const keys = (['duration', 'effort', 'notes', 'outcome', 'classDetails'] as const).filter(key =>
      JSON.stringify(changes[key]) !== JSON.stringify(key === 'outcome' ? outcome(baseline) : baseline[key]));
    const written = await mutate(next => {
      const index = next.logs.findIndex(log => log.id === baseline.id);
      if (index < 0) throw new Error('changed');
      const latest = next.logs[index];
      if (keys.some(key => {
        const prior = key === 'outcome' ? outcome(baseline) : baseline[key];
        const current = key === 'outcome' ? outcome(latest) : latest[key];
        return JSON.stringify(current) !== JSON.stringify(prior) && JSON.stringify(current) !== JSON.stringify(changes[key]);
      })) {
        editLog = latest;
        throw new Error('changed');
      }
      if (!keys.length) return false;
      const patch = Object.fromEntries(keys.map(key => [key, changes[key]]));
      const updated: Log = { ...latest, ...patch, outcome: keys.includes('outcome') ? changes.outcome : outcome(latest) };
      delete updated.completionMethod;
      next.logs[index] = updated;
      return true;
    });
    if (written) {
      editLog = undefined;
      notice = 'saved';
      void focusHeading();
    }
  }

  function isClub(plan: Pick<Prescription, 'activity' | 'category'>) {
    return plan.activity === 'club' || plan.category === 'combat-sports';
  }

  async function saveTemplate(item: Occurrence) {
    const category = item.planned.category ?? (item.planned.activity === 'club' ? 'combat-sports' : 'other');
    const stableSteps = workoutSteps(model, item, lang).map(step => ({
      ...step,
      ...(item.planned.exercises?.length ? { exercise: stepExercise(model, step) } : {}),
    }));
    const prescription = templatePrescription(item.planned, category, stableSteps);
    const id = model.uid();
    if (await mutate(next => {
      if (next.templates.some(row => row.id === id)) return false;
      next.templates.push({ id, prescription });
      return true;
    })) notice = 'templateSaved';
  }

  function openTemplateEditor(source: WorkoutTemplate, duplicate: boolean) {
    failure = undefined;
    notice = undefined;
    templateEdit = { source, id: duplicate ? model.uid() : source.id, duplicate };
    templateSteps = structuredClone(source.prescription.steps ?? []);
    void focusHeading();
  }

  async function saveTemplateEdit(event: SubmitEvent) {
    event.preventDefault();
    const edit = templateEdit;
    if (!edit) return;
    const values = new FormData(event.currentTarget as HTMLFormElement);
    const steps = readStepFields(model, values, templateSteps);
    const title = String(values.get('title') ?? '').trim();
    const duration = optionalNumber(values.get('duration'));
    const category = String(values.get('category')) as Category;
    const notes = String(values.get('notes') ?? '');
    if (!steps || !title || title.length > 120 || !numberInRange(duration, 1440)) {
      failure = 'invalidTemplate';
      return;
    }
    const prescription = templatePrescription({ ...edit.source.prescription, title, duration, notes }, category, steps);
    const written = await mutate(next => {
      const index = next.templates.findIndex(row => row.id === edit.id);
      if (edit.duplicate) {
        if (index >= 0) return false;
        next.templates.push({ id: edit.id, prescription });
      } else {
        if (index < 0 || JSON.stringify(next.templates[index]) !== JSON.stringify(edit.source)) throw new Error('changed');
        next.templates[index] = { id: edit.id, prescription };
      }
      return true;
    });
    if (written) {
      notice = 'templateSaved';
      templateEdit = undefined;
      void focusHeading();
    }
  }
</script>

{#snippet failureMessage()}
  {#if failure}<p class="training-error" role="alert">{t[failure]}</p>{/if}
{/snippet}

{#snippet booking(item: Occurrence)}
  <li class="booking">
    <a class="booking-link" href={occurrenceHash(item.id)}>
      <strong>{item.planned.title}</strong>
      <span>{categoryLabel(item.planned)} · {bookingDetails(item.planned)}</span>
    </a>
    {#if inProgress.has(item.id)}
      <span class="booking-in-progress">{t.unfinished}</span>
    {/if}
  </li>
{/snippet}

{#snippet logFields(log: Log | undefined, club: boolean)}
  <div class="training-fields">
    <label>{t.duration}<input name="duration" type="number" min="1" max="1440" value={log?.duration ?? ''} placeholder={t.unknown} /></label>
    <label>{t.effort}<input name="effort" type="number" min="1" max="10" value={log?.effort ?? ''} placeholder={t.unknown} /></label>
  </div>
  <label>{t.notes}<textarea name="notes" maxlength="4000" value={log?.notes ?? ''}></textarea></label>
  {#if club}
    <details open={Boolean(log?.classDetails)}>
      <summary>{t.moreDetails} <small>({t.optional})</small></summary>
      <div class="training-fields">
        <label>{t.focus}<input name="focus" maxlength="400" value={log?.classDetails?.focus ?? ''} /></label>
        <label>{t.rounds}<input name="rounds" type="number" min="1" max="1000" value={log?.classDetails?.rounds ?? ''} /></label>
      </div>
    </details>
  {/if}
{/snippet}

{#snippet activityPicker(selectedCategory: Category | null)}
  <label>{t.activity}
    <select name="category">
      {#each (model.categories as Category[]) as category}
        <option value={category} selected={category === (selectedCategory ?? 'other')}>{t.category[category]}</option>
      {/each}
    </select>
  </label>
{/snippet}

{#snippet resultsLabel(set: SetResult)}
  <span>
    {t.set(set.index + 1)}
    {set.reps === undefined ? '' : ' · ' + t.repsRecorded(set.reps)}
    {set.load === undefined ? '' : ' · ' + set.load + ' ' + set.unit}
  </span>
{/snippet}

<div class="training">
  {#if !snapshot}
    {#if loadError}
      <p class="training-error" role="alert">{t.loadError}</p>
      <button type="button" onclick={refresh}>{t.retry}</button>
    {:else}
      <p role="status">{t.loading}</p>
    {/if}
  {:else}
    {#if loadError}<p class="training-error" role="alert">{t.loadError}</p>{/if}
    {#if notice}
      <div class="training-actions">
        <p class="training-notice" role="status">{t[notice]}</p>
        {#if quickLog}
          <button type="button" onclick={() => undo(quickLog!)} disabled={busy}>{t.undo}</button>
          <button type="button" onclick={() => openLog(quickLog!)} disabled={busy}>{t.editDetails}</button>
        {/if}
      </div>
    {/if}
    {#if editLog}
      <div class="training-heading">
        <h1 bind:this={heading} tabindex="-1">{t.details}</h1>
        <button type="button" disabled={busy} onclick={() => { editLog = undefined; failure = undefined; void focusHeading(); }}>{t.close}</button>
      </div>
      <form class="training-form" onsubmit={saveDetails}>
        <h2>{editLog.title}</h2>
        <p class="training-meta">{displayDate(editLog.date, lang)} · {t.outcome[outcome(editLog)]}</p>
        <fieldset disabled={busy}>
          <label>{t.outcomeLabel}<select name="outcome">
            {#each (model.outcomes as Outcome[]) as choice}
              <option value={choice} selected={outcome(editLog) === choice}>{t.outcome[choice]}</option>
            {/each}
          </select></label>
          {@render logFields(editLog, isClub({ ...editLog, category: editLog.category ?? null }))}
        </fieldset>
        {@render failureMessage()}
        <button class="training-primary" type="submit" disabled={busy}>{busy ? t.adding : t.save}</button>
      </form>
    {:else if finishing}
      <div class="training-heading">
        <h1 bind:this={heading} tabindex="-1">{t.finishTitle}</h1>
        <button type="button" disabled={busy} onclick={() => { finishingId = undefined; failure = undefined; void focusHeading(); }}>{t.close}</button>
      </div>
      <form class="training-form" onsubmit={saveFinish}>
        <h2>{finishing.planned.title}</h2>
        {#if steps.length}<p class="training-meta">{t.stepsDone(stepsComplete, steps.length)} · {t.setComparison(
          [...resultRows.values()].flatMap(row => row.sets).filter(set => set.status === 'done').length,
          [...resultRows.values()].flatMap(row => row.sets).filter(measured).length)}</p>{/if}
        <fieldset disabled={busy}>
          <label>{t.outcomeLabel}<select name="outcome">
            {#each trainingOutcomes as choice}
              <option value={choice}>{t.outcome[choice]}</option>
            {/each}
          </select></label>
          <label>{t.date}<input name="date" type="date" required value={actualDate(finishing)} max={date} /></label>
          {@render logFields(undefined, isClub(finishing.planned))}
        </fieldset>
        {@render failureMessage()}
        <button class="training-primary" type="submit" disabled={busy}>{busy ? t.adding : t.saveWorkout}</button>
      </form>
    {:else if templateEdit}
      <div class="training-heading">
        <h1 bind:this={heading} tabindex="-1">{templateEdit.duplicate ? t.duplicateWorkout : t.editWorkout}</h1>
        <button type="button" disabled={busy} onclick={() => { templateEdit = undefined; failure = undefined; void focusHeading(); }}>{t.close}</button>
      </div>
      <form class="training-form" onsubmit={saveTemplateEdit}>
        <fieldset disabled={busy}>
          <label>{t.title}<input name="title" required maxlength="120" value={templateEdit.source.prescription.title} /></label>
          {@render activityPicker(templateEdit.source.prescription.category)}
          <label>{t.plannedDuration}<input name="duration" type="number" min="1" max="1440" value={templateEdit.source.prescription.duration ?? ''} /></label>
          <label>{t.notes}<textarea name="notes" maxlength="4000" value={templateEdit.source.prescription.notes}></textarea></label>
          <StepEditor {lang} {unit} bind:steps={templateSteps} />
        </fieldset>
        {@render failureMessage()}
        <button class="training-primary" type="submit" disabled={busy}>{t.saveWorkout}</button>
      </form>
    {:else if templatesOpen}
      <div class="training-heading">
        <h1 bind:this={heading} tabindex="-1">{t.templates}</h1>
        <button type="button" onclick={closePanel}>{t.back}</button>
      </div>
      {#if snapshot.templates.length}
        <section class="training-list">
          <ul>
            {#each snapshot.templates as template (template.id)}
              <li class="booking training-log">
                <div>
                  <strong>{template.prescription.title}</strong>
                  <p class="training-meta">{categoryLabel(template.prescription)}</p>
                </div>
                <div class="training-actions">
                  <button class="training-primary" type="button" onclick={() => openAdd(template)}>{t.useTemplate}</button>
                  <button type="button" onclick={() => openTemplateEditor(template, false)}>{t.editTemplate}</button>
                  <button type="button" onclick={() => openTemplateEditor(template, true)}>{t.duplicate}</button>
                </div>
              </li>
            {/each}
          </ul>
        </section>
      {:else}
        <p class="training-meta">{t.noTemplates}</p>
      {/if}
    {:else if adding}
      <div class="training-heading">
        <h1 bind:this={heading} tabindex="-1">{t.add}</h1>
        <button type="button" disabled={busy} onclick={closePanel}>{t.close}</button>
      </div>
      <form class="training-form" onsubmit={addTraining}>
        <fieldset disabled={busy}>
          <legend class="sr-only">{t.add}</legend>
          <div class="training-modes">
            {#each (['now', 'later', 'past'] as const) as choice}
              <label class:training-mode-active={mode === choice}>
                <input type="radio" name="mode" bind:group={mode} value={choice} />
                {choice === 'now' ? t.startNow : choice === 'later' ? t.schedule : t.past}
              </label>
            {/each}
          </div>
          {#if !templateForAdd && snapshot.templates.length}
            <label>{t.fromWorkout}<select onchange={event => {
              const template = snapshot?.templates.find(row => row.id === event.currentTarget.value);
              if (template) { templateForAdd = template; draftSteps = []; }
            }}>
              <option value="">{t.newWorkout}</option>
              {#each snapshot.templates as template (template.id)}<option value={template.id}>{template.prescription.title}</option>{/each}
            </select></label>
          {/if}
          <label>{t.title}<input name="title" required maxlength="120" value={templateForAdd?.prescription.title ?? ''} /></label>
          {@render activityPicker(templateForAdd?.prescription.category ?? null)}
          {#if mode !== 'now'}
            <div class="training-fields">
              <label>{t.date}
                <input name="date" type="date" required value={date} min={mode === 'later' ? date : undefined} max={mode === 'past' ? date : undefined} />
              </label>
              {#if mode === 'later'}
                <label>{t.time} <small>({t.optional})</small><input name="time" type="time" /></label>
              {/if}
            </div>
          {/if}
          <details>
            <summary>{mode === 'past' ? t.details : t.setup} <small>({t.optional})</small></summary>
            <div class="training-optional">
              <div class="training-fields">
                <label>{mode === 'past' ? t.duration : t.plannedDuration}<input name="duration" type="number" min="1" max="1440" value={mode === 'past' ? '' : templateForAdd?.prescription.duration ?? ''} /></label>
                {#if mode === 'past'}
                  <label>{t.effort}<input name="effort" type="number" min="1" max="10" /></label>
                {/if}
              </div>
              <label>{t.notes}<textarea name="notes" maxlength="4000" value={mode === 'past' ? '' : templateForAdd?.prescription.notes ?? ''}></textarea></label>
              {#if mode !== 'past' && !templateForAdd}
                <label>{t.stepsInput}<small>{t.stepsHelp}</small><textarea name="steps" rows="3" maxlength="12100"></textarea></label>
                <StepEditor {lang} {unit} bind:steps={draftSteps} />
              {/if}
            </div>
          </details>
        </fieldset>
        {@render failureMessage()}
        <button class="training-primary" type="submit" disabled={busy}>
          {busy ? t.adding : mode === 'now' ? t.start : mode === 'later' ? t.saveBooking : t.saveLog}
        </button>
      </form>
    {:else if selectedId}
      <a class="training-back" href="#today">{t.back}</a>
      {#if selected}
        <div class="training-session">
          <p class="training-meta">{categoryLabel(selected.planned)} · {bookingDetails(selected.planned)}</p>
          <h1 bind:this={heading} tabindex="-1">{selected.planned.title}</h1>
          {#if selected.planned.notes}<p class="training-notes">{selected.planned.notes}</p>{/if}
          {@render failureMessage()}
          {#if selectedLog}
            <div class="training-actions">
              <strong class="training-completed">{t.outcome[outcome(selectedLog)]}</strong>
              <button type="button" onclick={() => openLog(selectedLog!)} disabled={busy}>{t.details}</button>
              {#if selectedLog.completionMethod === 'quick'}
                <button type="button" onclick={() => undo(selectedLog!)} disabled={busy}>{t.undo}</button>
              {/if}
            </div>
          {:else if canComplete(selected)}
            <div class="training-actions">
              <button class="training-primary" type="button" onclick={() => complete(selected!.id)} disabled={busy}>{t.done}</button>
              <button type="button" onclick={() => { finishingId = selected!.id; failure = undefined; notice = undefined; void focusHeading(); }}
                disabled={busy}>{t.finish}</button>
            </div>
          {:else if selected.replacement}
            <p class="training-meta">{t.replacement}</p>
          {:else if selected.status === 'skipped'}
            <p class="training-meta">{t.skipped}</p>
          {/if}
          <button type="button" onclick={() => saveTemplate(selected!)} disabled={busy}>{t.saveTemplate}</button>
        </div>
        {#if steps.length}
          <datalist id="training-exercise-list">
            {#each [...model.exerciseById.values()] as movement (movement.id)}<option value={movement[lang]}></option>{/each}
          </datalist>
          <section class="training-list training-checklist">
            <div class="training-heading">
              <h2>{t.steps}</h2>
              <span class="training-meta">{t.stepsDone(stepsComplete, steps.length)}</span>
            </div>
            <ol>
              {#each steps as step (step.id)}
                {@const stepMark = stepStatus(step)}
                {@const isActive = activeStep?.id === step.id}
                {@const ready = !selectedLog && canComplete(selected)}
                {@const result = resultRows.get(step.id)}
                {@const plannedExercise = stepExercise(model, step)}
                {@const exercise = result?.exercise ?? plannedExercise}
                {@const substituted = exercise !== plannedExercise}
                {@const gym = Boolean(step.target || step.exercise || selected.planned.category === 'strength' || selected.planned.activity === 'strength')}
                {@const history = snapshot && gym ? previousResults(snapshot.logs, exercise, selectedLog?.id) : undefined}
                <li class="training-step" class:training-step-active={ready && isActive}>
                  {#snippet stepHeading()}
                    <div>
                      <strong>{substituted ? exerciseLabel(model, exercise, lang) : step.title}</strong>
                      {#if step.target}
                        <p class="training-meta">
                          {step.target.reps === undefined ? t.targetSets(step.target.count) : step.target.count + ' × ' + step.target.reps}
                          {step.target.load === undefined ? '' : ' · ' + step.target.load + ' ' + step.target.unit}
                        </p>
                      {/if}
                    </div>
                    <span>{stepMark === 'done' ? t.stepDone : stepMark === 'skipped' ? t.skipped : t.stepTodo}</span>
                  {/snippet}
                  {#if ready}
                    <div class="training-step-heading">
                      <button type="button" class="training-step-title" aria-expanded={isActive}
                        onclick={() => updateStep(selected!.id, step.id)} disabled={busy}>
                        {@render stepHeading()}
                      </button>
                      <button type="button" class="training-check" aria-pressed={stepMark === 'done'} disabled={busy}
                        aria-label={step.title + ' · ' + (stepMark === 'done' ? t.clearStep : t.markStep)}
                        onclick={() => updateStep(selected!.id, step.id, stepMarks.get(step.id) === 'done' ? 'clear' : 'done')}>{stepMark === 'done' ? '✓' : '○'}</button>
                    </div>
                  {:else}
                    <div class="training-step-title">{@render stepHeading()}</div>
                  {/if}
                  {#if (ready && isActive) || !ready}
                    <div class="training-step-body">
                      {#if substituted}<p class="training-meta">{t.originalExercise} · {step.title}</p>{/if}
                      {#if step.instructions}<p class="training-step-instructions">{step.instructions}</p>{/if}
                      {#if ready}
                        <div class="training-actions">
                          <button type="button" disabled={busy}
                            onclick={() => updateStep(selected!.id, step.id, stepMark === 'skipped' ? 'clear' : 'skipped')}>
                            {stepMark === 'skipped' ? t.clearStep : t.skipStep}
                          </button>
                        </div>
                        {#if gym}
                          <details>
                            <summary>{t.changeExercise}</summary>
                            <form class="training-substitute" onsubmit={event => changeExercise(event, step.id)}>
                              {#if result?.sets.length || stepMarks.get(step.id)}<p class="training-meta">{t.replaceExercise}</p>{/if}
                              <label>{t.exerciseName}
                                <input name="exercise" list="training-exercise-list" maxlength="120" required value={exerciseLabel(model, exercise, lang)} />
                              </label>
                              <div class="training-actions">
                                <button type="submit" disabled={busy}>{t.saveExercise}</button>
                                {#if substituted}<button type="submit" value="reset" formnovalidate disabled={busy}>{t.resetExercise}</button>{/if}
                              </div>
                            </form>
                          </details>
                          {#if history}
                            <div class="previous-results">
                              <strong>{t.previous}</strong>
                              <p class="training-meta">{displayDate(history.date, lang)}</p>
                              {#each history.results?.filter(row => row.exercise.trim().normalize('NFKC').toLowerCase() === exercise.trim().normalize('NFKC').toLowerCase()).flatMap(row => row.sets.filter(measured)) ?? [] as set}
                                {@render resultsLabel(set)}
                              {/each}
                            </div>
                          {/if}
                        {/if}
                      {/if}
                      {#if gym && ready}
                        {#each Array.from({ length: step.target?.count ?? 1 }, (_, index) => index) as index (index)}
                          <SetRow {lang} {index} {busy} readonly={false} result={result?.sets.find(set => set.index === index)} unit={step.target?.unit ?? unit}
                            onmark={async status => { await updateSet(selected!.id, step.id, index, before => ({ ...before, status })); }}
                            onresult={after => updateSet(selected!.id, step.id, index, before => ({ ...after, status: before.status ?? (measured(after) ? 'done' : undefined) }))} />
                        {/each}
                      {:else}
                        {#each result?.sets ?? [] as set (set.index)}
                          <SetRow {lang} index={set.index} {busy} readonly={true} result={set} unit={step.target?.unit ?? unit}
                            onmark={async () => {}} onresult={async () => false} />
                        {/each}
                      {/if}
                    </div>
                  {/if}
                </li>
              {/each}
            </ol>
          </section>
        {:else if !selectedLog && canComplete(selected)}
          <p class="training-meta">{t.noChecklist}</p>
        {/if}
      {:else}
        <h1 bind:this={heading} tabindex="-1">{t.workout}</h1>
        <p>{t.missing}</p>
      {/if}
    {:else}
      <div class="training-heading">
        <div>
          <h1 bind:this={heading} tabindex="-1">{t.today}</h1>
          <p class="training-meta">{displayDate(date, lang, { weekday: 'long', month: 'long' })}</p>
        </div>
        <div class="training-actions">
          <button type="button" onclick={() => { templatesOpen = true; failure = undefined; notice = undefined; void focusHeading(); }}>{t.templates}</button>
          <button class="training-primary" type="button" onclick={() => openAdd()} disabled={busy}>{t.add}</button>
        </div>
      </div>
      {@render failureMessage()}
      {#if activeCamp?.competition}
        {@const days = Math.round((Date.parse(activeCamp.competition.date) - Date.parse(date)) / 86400000)}
        <section class="training-camp">
          <a href={'#plan:' + activeCamp.id}>{activeCamp.title}</a>
          {#if postponed}<p>{camp.postponed}</p>
          {:else}
            <p>{days >= 0 ? camp.countdown(days) : displayDate(activeCamp.competition.date, lang)} · {camp[activeCamp.competition.dateStatus]}</p>
            {#if campPhase || campWeek?.focus}<p>{[campPhase?.name, campWeek?.focus].filter(Boolean).join(' · ')}</p>{/if}
          {/if}
        </section>
      {/if}
      <div class="training-columns">
        <div class="training-day">
          {#if next}
            <section class="training-next">
              <p class="training-next-label">{t.next}</p>
              <h2>{next.planned.title}</h2>
              <p class="training-meta">{categoryLabel(next.planned)} · {bookingDetails(next.planned)}</p>
              {#if next.planned.notes}<p class="training-next-notes">{next.planned.notes}</p>{/if}
              <div class="training-actions">
                <a class="training-button training-primary" href={occurrenceHash(next.id)}>
                  {inProgress.has(next.id) ? t.resume : t.open}
                </a>
                {#if canComplete(next)}
                  <button type="button" disabled={busy} onclick={() => complete(next!.id)}>{t.done}</button>
                {/if}
              </div>
            </section>
          {:else}
            <section class="training-next">
              <h2 class="training-empty">{hasTodayBookings ? t.emptyRemaining : t.empty}</h2>
              <p class="training-meta">{t.emptyHelp}</p>
            </section>
          {/if}
          {#each [{ kind: 'exact', title: t.late }, { kind: 'window', title: t.windows }, { kind: 'day', title: t.anytime }] as group (group.kind)}
            {@const rows = laterToday.filter(item => item.planned.placement.kind === group.kind)}
            {#if rows.length}
              <section class="training-list">
                <h2>{group.title}</h2>
                <ul>{#each rows as item (item.id)}{@render booking(item)}{/each}</ul>
              </section>
            {/if}
          {/each}
          {#if flexible.length}
            <section class="training-list">
              <h2>{t.flexible}</h2>
              <ul>{#each flexible as item (item.id)}{@render booking(item)}{/each}</ul>
            </section>
          {/if}
          {#if unfinished.length}
            <section class="training-list">
              <h2>{t.unfinished}</h2>
              <ul>{#each unfinished as item (item.id)}{@render booking(item)}{/each}</ul>
            </section>
          {/if}
          {#if recent.length}
            <section class="training-list training-history">
              <h2>{t.recent}</h2>
              <ul>
                {#each recent as log (log.id)}
                  <li class="booking training-log">
                    <div>
                      <strong>{log.title}</strong>
                      <p class="training-meta">{displayDate(log.date, lang)} · {t.outcome[outcome(log)]}{log.duration === null ? '' : ' · ' + t.minutes(log.duration)}</p>
                    </div>
                    <div class="training-actions">
                      <button type="button" aria-label={t.details + ' · ' + log.title} onclick={() => openLog(log)} disabled={busy}>{t.details}</button>
                      {#if log.completionMethod === 'quick'}
                        <button type="button" aria-label={t.undo + ' · ' + log.title} onclick={() => undo(log)} disabled={busy}>{t.undo}</button>
                      {/if}
                    </div>
                  </li>
                {/each}
              </ul>
            </section>
          {/if}
        </div>
        <aside class="training-side">
          <section class="training-week">
            <h2>{t.week}</h2>
            {#if thisWeek.length}
              <div class="training-week-count">
                <svg viewBox="0 0 36 36" aria-hidden="true">
                  <circle cx="18" cy="18" r="15.9" />
                  <circle class="training-week-ring" cx="18" cy="18" r="15.9" pathLength="100"
                    stroke-dasharray={(completed / thisWeek.length * 100) + ' 100'} />
                </svg>
                <p>{t.doneOf(completed, thisWeek.length)}</p>
              </div>
            {:else}
              <p class="training-meta">{t.noWeek}</p>
            {/if}
            <a class="training-back" href="#week">{t.openWeek}</a>
          </section>
          {#if upcoming.length}
            <section class="training-list">
              <h2>{t.upcoming}</h2>
              <ul>{#each upcoming.slice(0, 5) as item (item.id)}{@render booking(item)}{/each}</ul>
            </section>
          {/if}
        </aside>
      </div>
    {/if}
  {/if}
</div>

<style>
  .training-camp { display: grid; gap: .3rem; padding: .8rem 1rem; border: 1px solid var(--border);
    border-inline-start: .25rem solid var(--accent); border-radius: .75rem; background: var(--panel); }
  .training-camp a { color: var(--accent); font-weight: 700; }
  .training-camp p { margin: 0; color: var(--muted); }
  .training {
    width: 100%;
    min-width: 0;
    display: grid;
    gap: 1rem;
  }

  .training h1, .training h2, .training strong { overflow-wrap: anywhere; }
  .training h1 { line-height: 1.08; }
  .training h1:focus { outline: 0; }

  .training-heading {
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: center;
    gap: .7rem 1rem;
  }

  .training-heading .training-meta { margin-top: .45rem; }
  .training-meta { font-size: .9rem; color: var(--muted); line-height: 1.4; }
  .training-error { color: var(--danger); padding-block: .35rem; }
  .training-notice { color: var(--accent); padding-block: .35rem; }

  .training-columns {
    display: grid;
    grid-template-columns: minmax(0, 1.7fr) minmax(0, 1fr);
    align-items: start;
    gap: 1.4rem;
  }

  .training-day, .training-side, .training-list { display: grid; gap: .85rem; min-width: 0; }
  .training-day, .training-side { gap: 1.25rem; }

  .training-next, .training-session, .training-week, .training-form {
    display: grid;
    justify-items: start;
    align-content: start;
    gap: .85rem;
    padding: clamp(1rem, 2.7vw, 1.7rem);
    min-width: 0;
    border: 1px solid var(--border);
    border-radius: var(--radius);
    background: var(--panel);
  }

  .training-next, .training-session { background: #202020; }
  .training-next h2 {
    font: 800 clamp(1.8rem, 4.2vw, 3.6rem) / 1.04 var(--studio-display);
    letter-spacing: -.035em;
  }

  .training-next h2.training-empty { font-size: clamp(1.38rem, 2.8vw, 2.35rem); }
  .training-next-label { color: var(--accent); font-weight: 700; font-size: .88rem; }
  .training-notes, .training-next-notes { white-space: pre-wrap; overflow-wrap: anywhere; }
  .training-next-notes {
    display: -webkit-box;
    -webkit-box-orient: vertical;
    -webkit-line-clamp: 3;
    line-clamp: 3;
    overflow: hidden;
    color: var(--muted);
  }

  .training-actions { display: flex; flex-wrap: wrap; align-items: center; gap: .55rem; }
  .training button, .training-button { min-height: 44px; }
  .training-button, .training-back { display: inline-flex; align-items: center; }
  .training-button {
    border: 1px solid transparent;
    border-radius: 8px;
    padding: .58rem .85rem;
    text-decoration: none;
    font-weight: 700;
  }

  .training-primary {
    background: var(--studio-action);
    border-color: transparent;
    color: var(--ink);
    font-weight: 750;
  }

  .training-primary:hover { background: #dededb; }
  .training-back { min-height: 44px; width: fit-content; text-underline-offset: .2em; }

  .training-list ul, .training-list ol {
    display: grid;
    gap: .5rem;
    margin: 0;
    padding: 0;
    list-style: none;
  }

  .booking {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: .4rem .7rem;
    border: 1px solid var(--border);
    border-radius: 13px;
    background: var(--panel);
  }

  .booking-link {
    flex: 1;
    min-width: 0;
    display: grid;
    gap: .25rem;
    padding: .72rem .85rem;
    color: var(--text);
    text-decoration: none;
    border-radius: 12px;
  }

  .booking-link:hover { background: var(--panel-hover); }
  .booking-link span { color: var(--muted); font-size: .87rem; line-height: 1.35; }
  .booking-in-progress { flex: none; color: var(--accent); margin-inline-end: .75rem; font-size: .81rem; }
  .training-log { padding: .72rem .85rem; flex-wrap: wrap; }
  .training-log > div { min-width: 0; }

  .training-week { gap: .55rem; }
  .training-week-count { display: flex; align-items: center; gap: .8rem; }
  .training-week-count svg { width: 42px; height: 42px; flex: none; transform: rotate(-90deg); }
  .training-week-count circle { fill: none; stroke: var(--border); stroke-width: 3; }
  .training-week-count .training-week-ring { stroke: var(--accent); }
  .training-completed { color: var(--accent); }

  .training-session, .training-form, .training-checklist { width: min(100%, 44rem); }
  .training-step {
    background: var(--panel);
    border: 1px solid var(--border);
    border-radius: 13px;
  }

  .training-step-active { border-color: var(--accent); }
  .training-step-instructions { margin: 0; color: var(--muted); white-space: pre-line; }
  .training-step-heading { display: grid; grid-template-columns: minmax(0, 1fr) auto; align-items: stretch; }
  .training-step-heading .training-step-title { border-start-end-radius: 0; border-end-end-radius: 0; }
  .training-check { border: 0; border-inline-start: 1px solid var(--border); width: 48px; font-size: 1.2rem; }
  .training-check[aria-pressed="true"] { color: var(--accent); }
  .training-step-body { display: grid; gap: .55rem; padding: 0 .8rem .65rem; }
  .training-step-body:empty { display: none; }
  .training-step-body summary { min-height: 44px; align-content: center; cursor: pointer; }
  .training-substitute { display: grid; gap: .45rem; }
  .training-substitute label { display: grid; gap: .25rem; }
  .training-substitute input { min-height: 44px; min-width: 0; width: 100%; }
  .previous-results { display: grid; gap: .2rem; padding: .55rem .65rem; border: 1px solid var(--border); border-radius: 8px; }
  .previous-results span { color: var(--muted); font-size: .9rem; }
  .training-step-title {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: .75rem;
    padding: .65rem .8rem;
    width: 100%;
    min-height: 44px;
    text-align: start;
    border: 0;
    border-radius: inherit;
  }

  .training-step-title span { flex: none; color: var(--muted); font-size: .85rem; }

  .training-form fieldset, .training-optional {
    display: grid;
    gap: .85rem;
    min-width: 0;
    width: 100%;
    margin: 0;
    padding: 0;
    border: 0;
  }

  .training-form label { display: grid; gap: .35rem; }
  .training-form input, .training-form select, .training-form textarea {
    min-height: 44px;
    min-width: 0;
    max-width: 100%;
  }

  .training-form input[type="radio"] { min-height: auto; accent-color: var(--accent); }
  .training-fields { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: .75rem; }
  .training-form details > summary { min-height: 44px; align-content: center; cursor: pointer; }
  .training-modes { display: flex; flex-wrap: wrap; gap: .5rem; }
  .training-modes label {
    display: flex;
    gap: .4rem;
    align-items: center;
    min-height: 44px;
    padding: .45rem .65rem;
    border: 1px solid var(--border);
    border-radius: 8px;
    cursor: pointer;
  }

  .training-modes .training-mode-active { border-color: var(--accent); }

  @media (max-width: 820px) {
    .training-columns { grid-template-columns: minmax(0, 1fr); }
  }

  @media (max-width: 380px) {
    .training-fields { grid-template-columns: minmax(0, 1fr); }
  }
</style>
