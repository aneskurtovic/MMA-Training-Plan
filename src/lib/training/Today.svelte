<script lang="ts">
  import { onMount, tick } from 'svelte';
  import type { Locale } from '../shell';
  import { copy } from './copy';
  import {
    compareBookings, displayDate, localDate, localTime, makeLog, occurrenceFromHash, occurrenceHash, workoutSteps,
    type Category, type Log, type Marks, type Occurrence, type Planner, type Prescription, type Snapshot,
  } from './planner';

  type AddMode = 'now' | 'later' | 'past';
  type Failure = 'changed' | 'invalidDate' | 'invalidSteps' | 'invalidTitle' | 'invalidNumber' | 'saveError';
  type Notice = 'complete' | 'undone' | 'saved';
  let { model, lang }: { model: Planner; lang: Locale } = $props();
  let snapshot = $state.raw<Snapshot>();
  let clock = $state(new Date());
  let selectedId = $state<string | null>(null);
  let adding = $state(false);
  let mode = $state<AddMode>('now');
  let editLog = $state.raw<Log>();
  let busy = $state(false);
  let loadError = $state(false);
  let failure = $state<Failure>();
  let notice = $state<Notice>();
  let heading = $state<HTMLHeadingElement>();
  let pendingAddId: string | undefined;

  const t = $derived(copy[lang]);
  const timezone = $derived(snapshot?.profile?.timezone ?? model.timezone);
  const date = $derived(localDate(timezone, clock));
  const monday = $derived(model.monday(date));
  const sunday = $derived(model.shift(monday, 6));
  const occurrences = $derived(snapshot ? readOccurrences(snapshot).filter(item => item.status !== 'removed') : []);
  const linked = $derived(new Map(snapshot?.logs.flatMap(log => log.sessionId ? [[log.sessionId, log] as const] : [])));
  const inProgress = $derived(new Map(snapshot?.progress.map(item => [item.id, item])));
  const booked = $derived(occurrences.filter(item => item.status === 'planned' && !linked.has(item.id)).sort(compareBookings));
  const todays = $derived(booked.filter(item => item.planned.placement.date === date));
  const upcoming = $derived(booked.filter(item => item.planned.placement.date > date));
  const next = $derived(todays[0]);
  const hasTodayBookings = $derived(occurrences.some(item => item.planned.placement.date === date));
  const unfinished = $derived(booked.filter(item => item.planned.placement.date < date && inProgress.has(item.id)).reverse());
  const recent = $derived([...(snapshot?.logs ?? [])].reverse().sort((a, b) => b.date.localeCompare(a.date)).slice(0, 8));
  const thisWeek = $derived(occurrences.filter(item => model.inRange(item.planned.placement.date, monday, sunday)));
  const completed = $derived(thisWeek.filter(item => linked.has(item.id) && outcome(linked.get(item.id)!) === 'completed').length);
  const selected = $derived(occurrences.find(item => item.id === selectedId));
  const selectedLog = $derived(selectedId ? linked.get(selectedId) : undefined);
  const marks = $derived(selectedId ? inProgress.get(selectedId) : undefined);
  const steps = $derived(selected ? workoutSteps(model, selected, lang) : []);
  const stepMarks = $derived(new Map(marks?.steps.map(step => [step.id, step.status])));
  const activeStep = $derived(steps.find(step => step.id === marks?.stepId)
    ?? steps.find(step => !stepMarks.has(step.id)) ?? steps[0]);
  const stepsComplete = $derived(steps.filter(step => stepMarks.get(step.id) === 'done').length);

  function outcome(log: Log) {
    return log.outcome ?? 'completed';
  }

  function readOccurrences(state: Snapshot): Occurrence[] {
    return model.readOccurrences(state);
  }

  function canComplete(item: Occurrence) {
    return item.status === 'planned' && item.planned.placement.date <= localDate(item.planned.timezone, clock);
  }

  function categoryLabel(plan: Prescription) {
    const category = plan.category ?? plan.activity;
    return Object.hasOwn(t.category, category) ? t.category[category as keyof typeof t.category] : plan.activity;
  }

  function bookingDetails(plan: Prescription) {
    const dateLabel = plan.placement.date === date ? '' : displayDate(plan.placement.date, lang);
    const time = plan.placement.kind === 'exact' ? plan.placement.time : t.allDay;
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
        if (id) adding = false;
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
      failure = error instanceof Error && error.message === 'changed' ? 'changed' : 'saveError';
      return false;
    } finally {
      busy = false;
    }
  }

  function closePanel() {
    adding = false;
    editLog = undefined;
    failure = undefined;
    if (selectedId) window.location.hash = '#today';
    else void focusHeading();
  }

  function openAdd() {
    failure = undefined;
    notice = undefined;
    mode = 'now';
    pendingAddId = undefined;
    editLog = undefined;
    adding = true;
    void focusHeading();
  }

  function openLog(log: Log) {
    failure = undefined;
    notice = undefined;
    editLog = log;
    void focusHeading();
  }

  async function updateStep(itemId: string, stepId: string, change?: 'done' | 'skipped' | 'clear') {
    await mutate(next => {
      const item = readOccurrences(next).find(row => row.id === itemId && row.status === 'planned');
      if (!item || next.logs.some(log => log.sessionId === itemId)
        || !workoutSteps(model, item, lang).some(step => step.id === stepId)) throw new Error('changed');
      const prior = next.progress.find(row => row.id === itemId);
      const updated: Marks = { id: itemId, stepId, steps: prior?.steps ?? [] };
      if (change) {
        updated.steps = updated.steps.filter(step => step.id !== stepId);
        if (change !== 'clear') updated.steps.push({ id: stepId, status: change });
      } else if (prior?.stepId === stepId) {
        return false;
      }
      next.progress = [...next.progress.filter(row => row.id !== itemId), updated];
      return true;
    });
  }

  async function complete(itemId: string) {
    const id = model.uid();
    const written = await mutate(next => {
      const item = readOccurrences(next).find(row => row.id === itemId);
      if (!item || !canComplete(item)) throw new Error('changed');
      const existing = next.logs.find(log => log.sessionId === itemId);
      if (existing) {
        if (outcome(existing) === 'completed') return false;
        throw new Error('changed');
      }
      next.logs.push({ ...makeLog(model, id, itemId, item.planned), completionMethod: 'quick' });
      return true;
    });
    if (written) {
      notice = 'complete';
      if (selectedId) window.location.hash = '#today';
    }
  }

  async function undo(log: Log) {
    if (!log.sessionId || log.completionMethod !== 'quick') return;
    const removed = await mutate(next => {
      const current = next.logs.find(row => row.sessionId === log.sessionId);
      if (!current) return false;
      if (current.id !== log.id || current.completionMethod !== 'quick'
        || current.duration !== log.duration || current.effort !== log.effort || current.notes !== log.notes
        || current.date !== log.date || current.title !== log.title || current.timezone !== log.timezone
        || current.locationId !== log.locationId || current.periodId !== log.periodId
        || current.activity !== log.activity || current.category !== log.category
        || JSON.stringify(current.exercises) !== JSON.stringify(log.exercises)) throw new Error('changed');
      next.logs = next.logs.filter(row => row.id !== current.id);
      return true;
    });
    if (removed) notice = 'undone';
  }

  function optionalNumber(raw: FormDataEntryValue | null) {
    return raw === null || raw === '' ? null : Number(raw);
  }

  function numberInRange(value: number | null, max: number) {
    return value === null || (Number.isInteger(value) && value >= 1 && value <= max);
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
    if (lines.length > 100 || lines.some(line => line.length > 120)) { failure = 'invalidSteps'; return; }
    if (!numberInRange(duration, 1440) || !numberInRange(effort, 10)) { failure = 'invalidNumber'; return; }

    const id = pendingAddId ??= model.uid();
    const choice = mode;
    const planned: Prescription = {
      title, activity: category, category, timezone, notes: choice === 'past' ? '' : notes,
      duration: choice === 'past' ? null : duration,
      placement: time ? { kind: 'exact', date: scheduleDate, time } : { kind: 'day', date: scheduleDate },
      ...(lines.length ? { steps: lines.map((title, index) => ({ id: 'step-' + (index + 1), title })) } : {}),
    };
    const written = await mutate(next => {
      if (choice === 'past') {
        if (next.logs.some(log => log.id === id)) return false;
        next.logs.push({ ...makeLog(model, id, null, planned), duration, effort, notes });
      } else {
        if (readOccurrences(next).some(item => item.id === id)) return false;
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
    const values = new FormData(event.currentTarget as HTMLFormElement);
    const duration = optionalNumber(values.get('duration'));
    const effort = optionalNumber(values.get('effort'));
    const notes = String(values.get('notes') ?? '');
    if (!numberInRange(duration, 1440) || !numberInRange(effort, 10)) { failure = 'invalidNumber'; return; }
    const changes = { duration, effort, notes };
    const keys = (['duration', 'effort', 'notes'] as const).filter(key => changes[key] !== baseline[key]);
    const written = await mutate(next => {
      const index = next.logs.findIndex(log => log.id === baseline.id);
      if (index < 0) throw new Error('changed');
      const latest = next.logs[index];
      if (keys.some(key => latest[key] !== baseline[key] && latest[key] !== changes[key])) {
        editLog = latest;
        throw new Error('changed');
      }
      if (!keys.length) return false;
      next.logs[index] = {
        ...latest,
        duration: keys.includes('duration') ? duration : latest.duration,
        effort: keys.includes('effort') ? effort : latest.effort,
        notes: keys.includes('notes') ? notes : latest.notes,
        outcome: outcome(latest),
      };
      return true;
    });
    if (written) {
      editLog = undefined;
      notice = 'saved';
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
    {#if notice}<p class="training-notice" role="status">{t[notice]}</p>{/if}
    {#if editLog}
      <div class="training-heading">
        <h1 bind:this={heading} tabindex="-1">{t.details}</h1>
        <button type="button" disabled={busy} onclick={() => { editLog = undefined; failure = undefined; void focusHeading(); }}>{t.close}</button>
      </div>
      <form class="training-form" onsubmit={saveDetails}>
        <h2>{editLog.title}</h2>
        <p class="training-meta">{displayDate(editLog.date, lang)} · {t.outcome[outcome(editLog)]}</p>
        <fieldset disabled={busy}>
          <div class="training-fields">
            <label>{t.duration}<input name="duration" type="number" min="1" max="1440" value={editLog.duration ?? ''} placeholder={t.unknown} /></label>
            <label>{t.effort}<input name="effort" type="number" min="1" max="10" value={editLog.effort ?? ''} placeholder={t.unknown} /></label>
          </div>
          <label>{t.notes}<textarea name="notes" maxlength="4000" value={editLog.notes}></textarea></label>
        </fieldset>
        {@render failureMessage()}
        <button class="training-primary" type="submit" disabled={busy}>{busy ? t.adding : t.save}</button>
      </form>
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
          <label>{t.title}<input name="title" required maxlength="120" /></label>
          <label>{t.activity}
            <select name="category">
              {#each (model.categories as Category[]) as category}
                <option value={category} selected={category === 'other'}>{t.category[category]}</option>
              {/each}
            </select>
          </label>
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
                <label>{mode === 'past' ? t.duration : t.plannedDuration}<input name="duration" type="number" min="1" max="1440" /></label>
                {#if mode === 'past'}
                  <label>{t.effort}<input name="effort" type="number" min="1" max="10" /></label>
                {/if}
              </div>
              <label>{t.notes}<textarea name="notes" maxlength="4000"></textarea></label>
              {#if mode !== 'past'}
                <label>{t.stepsInput}<small>{t.stepsHelp}</small><textarea name="steps" rows="3" maxlength="12100"></textarea></label>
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
            <button class="training-primary" type="button" onclick={() => complete(selected!.id)} disabled={busy}>{t.finish}</button>
          {:else if selected.status === 'skipped'}
            <p class="training-meta">{t.skipped}</p>
          {/if}
        </div>
        {#if steps.length}
          <section class="training-list training-checklist">
            <div class="training-heading">
              <h2>{t.steps}</h2>
              <span class="training-meta">{t.stepsDone(stepsComplete, steps.length)}</span>
            </div>
            <ol>
              {#each steps as step (step.id)}
                {@const stepMark = stepMarks.get(step.id)}
                {@const isActive = activeStep?.id === step.id}
                <li class="training-step" class:training-step-active={isActive}>
                  {#if selectedLog || !canComplete(selected)}
                    <div class="training-step-title">
                      <strong>{step.title}</strong>
                      <span>{stepMark === 'done' ? t.stepDone : stepMark === 'skipped' ? t.skipped : t.stepTodo}</span>
                    </div>
                    {#if step.instructions}<p class="training-step-instructions">{step.instructions}</p>{/if}
                  {:else}
                    <button type="button" class="training-step-title" aria-expanded={isActive}
                      onclick={() => updateStep(selected!.id, step.id)} disabled={busy}>
                      <strong>{step.title}</strong>
                      <span>{stepMark === 'done' ? t.stepDone : stepMark === 'skipped' ? t.skipped : t.stepTodo}</span>
                    </button>
                    {#if isActive}
                      {#if step.instructions}<p class="training-step-instructions">{step.instructions}</p>{/if}
                      <div class="training-actions training-step-actions">
                        <button type="button" disabled={busy}
                          onclick={() => updateStep(selected!.id, step.id, stepMark === 'done' ? 'clear' : 'done')}>
                          {stepMark === 'done' ? t.clearStep : t.markStep}
                        </button>
                        <button type="button" disabled={busy}
                          onclick={() => updateStep(selected!.id, step.id, stepMark === 'skipped' ? 'clear' : 'skipped')}>
                          {stepMark === 'skipped' ? t.clearStep : t.skipStep}
                        </button>
                      </div>
                    {/if}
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
        <button class="training-primary" type="button" onclick={openAdd} disabled={busy}>{t.add}</button>
      </div>
      {@render failureMessage()}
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
          {#if todays.length > 1}
            <section class="training-list">
              <h2>{t.late}</h2>
              <ul>{#each todays.slice(1) as item (item.id)}{@render booking(item)}{/each}</ul>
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
  .training-step-instructions { margin: 0; padding: 0 .8rem .65rem; color: var(--muted); white-space: pre-line; }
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
  .training-step-actions { padding: 0 .8rem .65rem; }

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
