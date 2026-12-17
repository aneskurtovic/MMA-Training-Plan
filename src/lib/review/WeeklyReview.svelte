<script lang="ts">
  import { onMount, tick } from 'svelte';
  import type { Locale } from '../shell';
  import { copy as trainingCopy } from '../training/copy';
  import {
    displayDate, localDate, makeLog, occurrenceHash,
    type Category, type Log, type Occurrence, type Outcome, type Planner, type Prescription, type Snapshot,
  } from '../training/planner';
  import { numberInRange, optionalNumber } from '../training/workout';
  import { reviewCopy } from './copy';
  import { isEmptyWeek, logOutcome, weeklySummary } from './summary';
  import {planningReminderTime, reminderSettingsKey, timeInZone} from './reminder-time';

  type Correction = { log?: Log; item?: Occurrence };
  let { model, lang, account, weekStart }: { model: Planner; lang: Locale; account: string; weekStart?: string } = $props();
  const t = $derived(reviewCopy[lang]);
  const labels = $derived(trainingCopy[lang]);
  let snapshot = $state.raw<Snapshot>();
  let clock = $state(new Date());
  let plannedReminderTime = $state('00:00');
  let editing = $state.raw<Correction>();
  let editor = $state<HTMLElement>();
  let busy = $state(false);
  let loadFailed = $state(false);
  let error = $state<'failed' | 'changed' | 'invalid'>();
  let notice = $state<'saved' | 'checkInSaved' | 'copied'>();
  const timezone = $derived(snapshot?.profile?.timezone ?? model.timezone);
  const today = $derived(localDate(timezone, clock));
  const currentWeek = $derived(model.monday(today));
  const start = $derived(weekStart ?? model.shift(currentWeek, -7));
  const summary = $derived(snapshot ? weeklySummary(model, snapshot, start, today) : undefined);
  const nextWeek = $derived(model.shift(currentWeek, 7));
  const reminder = $derived(snapshot && (!weekStart || start === currentWeek) && snapshot.weekReminder
    && timeInZone(clock, timezone) >= plannedReminderTime
    && snapshot.dismissedWeekReminder !== nextWeek && isEmptyWeek(model, snapshot, nextWeek));
  const checkIn = $derived(snapshot?.weekCheckIns.find(row => row.id === start));
  const adjustable = $derived(snapshot?.plans.find(row => row.status === 'active' && row.end >= today));
  const number = $derived(new Intl.NumberFormat(lang));
  const percent = $derived(new Intl.NumberFormat(lang, { style: 'percent', maximumFractionDigits: 1 }));

  async function refresh() {
    try {
      const current = await model.load() as Snapshot;
      if (!snapshot || current.revision >= snapshot.revision) snapshot = current;
      loadFailed = false;
    } catch {
      loadFailed = true;
    }
  }

  onMount(() => {
    const wake = () => { clock = new Date(); void refresh(); };
    const updateReminderTime = () => { plannedReminderTime = planningReminderTime(account); };
    const storageChanged = (event: StorageEvent) => {
      if (event.key === reminderSettingsKey(account)) updateReminderTime();
    };
    updateReminderTime();
    window.addEventListener('sylar:reminders-change', updateReminderTime);
    window.addEventListener('storage', storageChanged);
    const events = ['focus', 'sylar:local-change', 'sylar:cloud-change'];
    let timer: number;
    function nextMinute() {
      clock = new Date();
      timer = window.setTimeout(nextMinute, 60000 - clock.valueOf() % 60000);
    }
    nextMinute();
    void refresh();
    for (const event of events) window.addEventListener(event, wake);
    return () => {
      window.clearTimeout(timer);
      window.removeEventListener('sylar:reminders-change', updateReminderTime);
      window.removeEventListener('storage', storageChanged);
      for (const event of events) window.removeEventListener(event, wake);
    };
  });

  async function commit(edit: (state: Snapshot) => void) {
    if (busy) return false;
    busy = true;
    notice = undefined;
    error = undefined;
    try {
      for (let attempt = 0; attempt < 3; attempt++) {
        const current = await model.load() as Snapshot;
        const next = structuredClone(current);
        edit(next);
        try {
          snapshot = await model.commit(next, current.revision) as Snapshot;
          window.dispatchEvent(new Event('sylar:local-change'));
          return true;
        } catch (error) {
          if (!(error instanceof Error) || error.message !== 'stale') throw error;
        }
      }
      throw new Error('changed');
    } catch (reason) {
      error = reason instanceof Error && reason.message === 'changed' ? 'changed' : 'failed';
      return false;
    } finally {
      busy = false;
    }
  }

  function open(item?: Occurrence, log?: Log) {
    editing = { item, log };
    error = undefined;
    notice = undefined;
    void tick().then(() => {
      editor?.focus({ preventScroll: true });
      editor?.scrollIntoView({ block: 'nearest' });
    });
  }

  function categoryLabel(category: string) {
    return Object.hasOwn(labels.category, category) ? labels.category[category as keyof typeof labels.category] : category;
  }

  function planText(plan: Prescription) {
    const { placement, duration } = plan;
    const time = placement.kind === 'exact' ? placement.time : placement.kind === 'window'
      ? placement.start + '–' + placement.end : placement.kind === 'week' ? t.weekOnly : t.day;
    return [displayDate(placement.date, lang), time, duration === null ? '' : duration + ' min'].filter(Boolean).join(' · ');
  }

  function actualText(log: Log) {
    return [displayDate(log.date, lang), labels.outcome[logOutcome(log)],
      log.duration === null ? '' : log.duration + ' min', log.effort === null ? '' : log.effort + '/10']
      .filter(Boolean).join(' · ');
  }

  function parts(counts: NonNullable<typeof summary>['counts']) {
    return (Object.entries(counts) as [keyof typeof counts, number][])
      .filter(([, count]) => count > 0).map(([key, count]) => count + ' ' + t[key]).join(' · ');
  }

  function defaultActualDate(item: Occurrence) {
    const placement = item.planned.placement;
    const end = placement.kind === 'week' ? model.shift(placement.date, 6) : placement.date;
    return end < today ? end : today;
  }

  async function correct(event: SubmitEvent) {
    event.preventDefault();
    const selected = editing;
    if (!selected) return;
    const data = new FormData(event.currentTarget as HTMLFormElement);
    const date = String(data.get('date') ?? '');
    const title = String(data.get('title') ?? '').trim();
    const category = String(data.get('category') ?? '');
    const outcome = String(data.get('outcome')) as Outcome;
    const duration = optionalNumber(data.get('duration'));
    const effort = optionalNumber(data.get('effort'));
    const notes = String(data.get('notes') ?? '');
    if (!model.isDate(date) || date > today || !title || title.length > 120
      || !model.outcomes.includes(outcome) || !numberInRange(duration, 1440) || !numberInRange(effort, 10)) {
      error = 'invalid';
      return;
    }
    const id = selected.log?.id ?? model.uid();
    if (await commit(state => {
      const item = selected.item ? model.findOccurrence(state, selected.item.id) as Occurrence | undefined : undefined;
      const existing = state.logs.find(log => log.id === id);
      if (selected.log ? JSON.stringify(existing) !== JSON.stringify(selected.log)
        : !selected.item || !item || item.status === 'removed'
          || JSON.stringify(item.planned) !== JSON.stringify(selected.item.planned)
          || JSON.stringify(item.replacement) !== JSON.stringify(selected.item.replacement)
          || state.logs.some(log => log.sessionId === item.id)) throw new Error('changed');
      if (!existing && item) model.retainOccurrence(state, item.id);
      const base = existing ?? makeLog(model, id, item!.id, item!.planned, date);
      const { completionMethod: _quick, ...details } = base;
      const activity = model.categories.includes(category)
        ? { category: category as Category, activity: model.legacyActivity(category) as Log['activity'] }
        : {};
      const next = { ...details, ...activity, date, title, duration, effort, notes, outcome };
      if (existing) state.logs = state.logs.map(log => log.id === id ? next : log);
      else state.logs.push(next);
    })) {
      editing = undefined;
      notice = 'saved';
    }
  }

  async function saveCheckIn(event: SubmitEvent) {
    event.preventDefault();
    const values = new FormData(event.currentTarget as HTMLFormElement);
    const text = (key: string) => String(values.get(key) ?? '').trim();
    const updated = { id: start, difficulty: text('difficulty'), recovery: text('recovery'), realism: text('realism'), notes: text('notes') };
    const before = checkIn;
    if (await commit(state => {
      if (JSON.stringify(state.weekCheckIns.find(row => row.id === updated.id)) !== JSON.stringify(before)) throw new Error('changed');
      state.weekCheckIns = state.weekCheckIns.filter(row => row.id !== updated.id);
      if (updated.difficulty || updated.recovery || updated.realism || updated.notes) state.weekCheckIns.push(updated);
    })) notice = 'checkInSaved';
  }

  async function copySummary() {
    if (!summary) return;
    error = undefined;
    try {
      const details = [
        start + ' – ' + model.shift(start, 6),
        summary.actuals.length + ' ' + t.sessions,
        t.time + ' ' + summary.minutes + ' (' + summary.timed + '/' + summary.actuals.length + ' ' + t.durationCoverage + ')',
        parts(summary.counts),
        summary.score === null ? '' : t.consistency + ' ' + percent.format(summary.score),
        ...[...summary.categories].map(([category, count]) => categoryLabel(category) + ' · ' + count),
      ];
      await navigator.clipboard.writeText(details.filter(Boolean).join('\n'));
      notice = 'copied';
    } catch {
      error = 'failed';
    }
  }
</script>

{#snippet planningNotice()}
  {#if reminder}
    <div class="review-notice">
      <strong>{t.empty}</strong>
      <div class="review-actions">
        <a href={'#week:' + nextWeek}>{t.openWeek}</a>
        <button type="button" onclick={() => commit(state => { state.dismissedWeekReminder = nextWeek; })} disabled={busy}>{t.dismiss}</button>
      </div>
    </div>
  {/if}
{/snippet}

{#if !weekStart}
  {#if summary?.misses.length}
    <div class="review-notice">
      <strong>{t.missedNotice(summary.misses.length)}</strong>
      <a href={'#week:' + start}>{t.lastWeek}</a>
    </div>
  {/if}
  {@render planningNotice()}
{:else if !summary}
  {#if loadFailed}
    <div class="review-notice" role="alert">{t.failed} <button type="button" onclick={refresh}>{t.retry}</button></div>
  {:else}
    <p role="status">{t.loading}</p>
  {/if}
{:else}
  <section class="review" aria-labelledby="weekly-review-heading">
    <h2 id="weekly-review-heading">{t.review}</h2>
    <div class="review-metrics">
      <div>
        <strong>{summary.actuals.length}</strong>
        <span>{t.sessions}</span>
      </div>
      <div>
        <strong>{summary.timed ? number.format(summary.minutes) : '—'}</strong>
        <span>{t.time}</span>
        <small>{summary.timed}/{summary.actuals.length} {t.durationCoverage}</small>
      </div>
      <div>
        <strong>{summary.measured ? number.format(summary.load) : '—'}</strong>
        <span>{t.load}</span>
        <small>{summary.measured}/{summary.actuals.length} {t.loadCoverage}</small>
      </div>
    </div>
    {#if parts(summary.counts) || summary.extras || summary.restDays.length}
      <p class="review-meta">
        {[parts(summary.counts), summary.extras && summary.extras + ' ' + t.extra,
          summary.restDays.length && summary.restDays.length + ' ' + t.rest].filter(Boolean).join(' · ')}
      </p>
    {/if}
    {#if summary.score !== null}
      <div class="review-consistency">
        <strong>{percent.format(summary.score)} {t.consistency}</strong>
        <small>{summary.essential} {t.essential} · {parts(summary.essentialCounts)}</small>
      </div>
    {/if}

    {#if notice}<p role="status">{t[notice]}</p>{/if}
    {#if error && !editing}<p role="alert">{t[error]}</p>{/if}
    {#if summary.misses.length}
      <div class="review-notice">
        <h3>{t.missedNotice(summary.misses.length)}</h3>
        <ul>
          {#each summary.misses as row (row.item.id)}
            <li class="review-row">
              <div><strong>{row.item.planned.title}</strong><small>{planText(row.item.original)}</small></div>
              <button type="button" onclick={() => open(row.item)} disabled={busy}>{t.log}</button>
            </li>
          {/each}
        </ul>
      </div>
    {/if}

    {#if editing}
      {@const log = editing.log}
      {@const item = editing.item}
      {@const category = log?.category ?? (log ? undefined : item?.planned.category)}
      <div class="review-editor" role="region" aria-label={log ? t.correct : t.log} tabindex="-1" bind:this={editor}>
        <h3>{log ? t.correct : t.log}</h3>
        {#if item}
          <p class="review-meta">{t.planned} · {item.planned.title} · {planText(item.planned)}</p>
          {#if JSON.stringify(item.original) !== JSON.stringify(item.planned)}
            <p class="review-meta">{t.original} · {item.original.title} · {planText(item.original)}</p>
          {/if}
        {/if}
        <form onsubmit={correct}>
          <fieldset disabled={busy}>
            <label>{t.actualName}<input name="title" required maxlength="120" value={log?.title ?? item?.planned.title} /></label>
            <label>{labels.activity}
              <select name="category">
                {#if !category}<option value="" selected>{categoryLabel(log?.activity ?? item?.planned.activity ?? 'other')}</option>{/if}
                {#each model.categories as kind}
                  <option value={kind} selected={kind === category}>{categoryLabel(kind)}</option>
                {/each}
              </select>
            </label>
            <div class="review-fields">
              <label>{t.actualDate}<input name="date" type="date" max={today} required value={log?.date ?? (item && defaultActualDate(item))} /></label>
              <label>{t.outcome}
                <select name="outcome">
                  {#each model.outcomes as outcome}
                    <option value={outcome} selected={outcome === (log ? logOutcome(log) : 'completed')}>{labels.outcome[outcome as Outcome]}</option>
                  {/each}
                </select>
              </label>
              <label>{labels.duration}<input name="duration" type="number" min="1" max="1440" value={log?.duration ?? ''} /></label>
              <label>{labels.effort}<input name="effort" type="number" min="1" max="10" value={log?.effort ?? ''} /></label>
            </div>
            <label>{labels.notes}<textarea name="notes" maxlength="4000" value={log?.notes ?? ''}></textarea></label>
          </fieldset>
          {#if error}<p role="alert">{t[error]}</p>{/if}
          <div class="review-actions">
            <button class="review-primary" type="submit" disabled={busy}>{t.save}</button>
            <button type="button" disabled={busy} onclick={() => { editing = undefined; error = undefined; }}>{t.cancel}</button>
          </div>
        </form>
      </div>
    {/if}

    <details class="review-details">
      <summary>{t.weekDetail}</summary>
      <div class="review-details-body">
        {#if summary.recommended}<p>{summary.recommended} {t.recommended}</p>{/if}
        {#if summary.categories.size}
          <p>{[...summary.categories].map(([category, count]) => categoryLabel(category) + ' ' + count).join(' · ')}</p>
        {/if}
        <h3>{t.training}</h3>
        {#if summary.logs.length}
          <ul>
            {#each [...summary.logs].sort((a, b) => b.date.localeCompare(a.date)) as log (log.id)}
              {@const item = snapshot && log.sessionId ? model.findOccurrence(snapshot, log.sessionId) as Occurrence | undefined : undefined}
              <li class="review-row">
                <div>
                  {#if item}<a href={occurrenceHash(item.id)}>{log.title}</a>{:else}<strong>{log.title}</strong>{/if}
                  <small>{t.recorded} · {actualText(log)}</small>
                  {#if item}<small>{t.planned} · {planText(item.planned)}</small>{/if}
                </div>
                <button type="button" onclick={() => open(item, log)} disabled={busy}>{t.correct}</button>
              </li>
            {/each}
          </ul>
        {:else}
          <p>{t.noHistory}</p>
        {/if}
        <form onsubmit={saveCheckIn}>
          <fieldset disabled={busy}>
            <legend>{t.checkIn}</legend>
            <div class="review-fields">
              <label>{t.difficulty}<input name="difficulty" maxlength="1000" value={checkIn?.difficulty ?? ''} /></label>
              <label>{t.recovery}<input name="recovery" maxlength="1000" value={checkIn?.recovery ?? ''} /></label>
            </div>
            <label>{t.realism}<input name="realism" maxlength="1000" value={checkIn?.realism ?? ''} /></label>
            <label>{t.feedback}<textarea name="notes" maxlength="1000" value={checkIn?.notes ?? ''}></textarea></label>
          </fieldset>
          <button type="submit" disabled={busy}>{t.saveCheckIn}</button>
        </form>
        {#if adjustable}<a href={'#plan:' + adjustable.id}>{t.adjust}</a>{/if}
        {#if summary.actuals.length || summary.scheduled.length}
          <div>
            <button type="button" onclick={copySummary}>{t.copy}</button>
          </div>
        {/if}
        {#if start === currentWeek && snapshot}
          <label class="review-checkbox">
            <input type="checkbox" checked={snapshot.weekReminder} disabled={busy}
              onchange={(event) => {
                const checked = event.currentTarget.checked;
                void commit(state => { state.weekReminder = checked; }).then(saved => {
                  if (!saved && event.target instanceof HTMLInputElement) event.target.checked = !checked;
                });
              }} />
            {t.reminder}
          </label>
        {/if}
      </div>
    </details>

    {@render planningNotice()}
  </section>
{/if}

<style>
  .review, .review-notice, .review-editor, .review-fields, form, fieldset, .review-details-body {
    display: grid;
    gap: .75rem;
    min-width: 0;
  }
  .review, .review-notice, .review-editor {
    background: var(--panel);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: clamp(.9rem, 2.5vw, 1.4rem);
  }
  .review-notice { border-color: color-mix(in srgb, var(--accent) 45%, var(--border)); margin-block: .75rem; }
  .review .review-notice, .review .review-editor { margin-block: 0; background: var(--bg); }
  h2, h3, p, ul { margin: 0; }
  ul { list-style: none; padding: 0; }
  h2 { font: 750 1.15rem/1.2 var(--studio-display); }
  h3 { font-size: 1rem; }
  .review-metrics { display: grid; gap: .5rem; grid-template-columns: repeat(3, minmax(0, 1fr)); }
  .review-metrics > div { display: grid; gap: .25rem; align-content: start; padding: .6rem; background: var(--bg); border-radius: 12px; }
  .review-metrics strong { font: 750 clamp(1.15rem, 4vw, 1.8rem)/1 var(--studio-display); }
  .review-metrics span { font-size: .81rem; }
  .review small, .review-notice small, .review-meta { display: block; color: var(--muted); line-height: 1.35; }
  .review-consistency { display: flex; gap: .35rem .8rem; flex-wrap: wrap; align-items: baseline; }
  .review-consistency strong, a { color: var(--accent); }
  .review-row { display: flex; align-items: start; justify-content: space-between; gap: .65rem; padding-block: .6rem; border-bottom: 1px solid var(--border); }
  .review-row > div { min-width: 0; overflow-wrap: anywhere; }
  .review-row:last-child { border-bottom: none; }
  .review-row button { flex: none; }
  .review-actions { display: flex; flex-wrap: wrap; gap: .5rem; align-items: center; }
  button, summary, a { min-height: 44px; }
  button { padding: .45rem .7rem; }
  .review-primary { background: var(--accent); color: var(--ink); border-color: var(--accent); }
  summary { cursor: pointer; padding-block: .65rem; }
  a { display: inline-flex; align-items: center; width: fit-content; }
  fieldset { border: 0; padding: 0; margin: 0; }
  legend { padding: 0 0 .4rem; font-weight: 700; }
  .review-fields { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  label { display: grid; gap: .35rem; min-width: 0; }
  input, select, textarea { box-sizing: border-box; min-width: 0; width: 100%; min-height: 44px; }
  .review-checkbox { display: flex; align-items: center; gap: .65rem; }
  .review-checkbox input { width: 1.25rem; min-height: 44px; }
  @media (max-width: 370px) { .review-metrics > div { padding: .45rem; } .review-fields { grid-template-columns: 1fr; } }
</style>
