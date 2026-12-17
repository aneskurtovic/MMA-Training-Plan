<script lang="ts">
  import {workspaceCopy} from '../ai/workspace-copy';
  import { obligationState } from '../plans/lifecycle';
  import { planCopy } from '../plans/copy';
  import { campCopy } from '../plans/camp-copy';
  import { planRestOn } from '../plans/types';
  import { onMount, tick, type Snippet } from 'svelte';
  import type { Locale } from '../shell';
  import { copy as trainingCopy } from '../training/copy';
  import {
    compareBookings, displayDate, localDate, occurrenceHash,
    type Category, type ClubOption, type Occurrence, type Placement, type Planner, type Prescription,
    type Priority, type Replacement, type Snapshot,
  } from '../training/planner';
  import { calendarCopy } from './copy';
  import { formText, getPlacement, hasBooking, normalizedTitle, sameTimetable, updateBooking, warnings } from './schedule';
  import './week.css';

  type Panel =
    | { kind: 'add' | 'rest' | 'option'; id: string; date: string }
    | { kind: 'end'; id: string; option: ClubOption }
    | { kind: 'move' | 'skip' | 'restore' | 'replace'; id: string; item: Occurrence };

  type Finding = ReturnType<typeof warnings>;
  type Edit = (current: Snapshot, accepted?: Finding) => boolean;

  class ReviewWarning extends Error {
    readonly findings: Finding;
    readonly proposal: Prescription;

    constructor(findings: Finding, proposal: Prescription) {
      super('warning');
      this.findings = findings;
      this.proposal = proposal;
    }
  }

  let { model, lang, review }: { model: Planner; lang: Locale; review?: Snippet<[weekStart: string]> } = $props();
  const t = $derived(calendarCopy[lang]);
  const training = $derived(trainingCopy[lang]);
  let snapshot = $state.raw<Snapshot>();
  let selection = $state<string>();
  let clock = $state(new Date());
  let panel = $state.raw<Panel>();
  let timing = $state<Placement['kind']>('day');
  let replacementSource = $state('new');
  let failure = $state<'loadError' | 'saveError' | 'changed' | 'invalid' | 'existingSlot'>();
  let success = $state(false);
  let busy = $state(false);
  let pending = $state.raw<{ edit: Edit; warning: ReviewWarning }>();
  let editor = $state<HTMLElement>();
  let timetable = $state<HTMLDetailsElement>();

  const timezone = $derived(snapshot?.profile?.timezone ?? model.timezone);
  const today = $derived(localDate(timezone, clock));
  const weekStart = $derived(selection ?? model.monday(today));
  const days = $derived(model.range(weekStart, model.shift(weekStart, 6)));
  const bounds = $derived({ start: weekStart, end: days.at(-1) ?? weekStart });
  const entries = $derived(snapshot
    ? (model.readOccurrences(snapshot, bounds) as Occurrence[]).filter(item => {
      if (item.status === 'removed' || !model.inRange(item.planned.placement.date, bounds.start, bounds.end)) return false;
      const availability = obligationState(model, snapshot!, item);
      const lastDate = item.planned.placement.kind === 'week' ? model.shift(item.planned.placement.date, 6) : item.planned.placement.date;
      return availability === 'eligible' || snapshot!.logs.some(log => log.sessionId === item.id)
        || (availability === 'queued' && lastDate >= today && snapshot!.plans.some(plan => plan.id === item.planId && plan.status === 'upcoming'));
    }).sort(compareBookings)
    : []);
  const displayedBookingIds = $derived(new Set(entries.map(item => item.id)));
  const detachedLogs = $derived(snapshot?.logs.filter(log => !log.sessionId || !displayedBookingIds.has(log.sessionId)) ?? []);
  const logged = $derived(new Map(snapshot?.logs.filter(log => log.sessionId).map(log => [log.sessionId!, log])));
  const flexible = $derived(entries.filter(item => item.planned.placement.kind === 'week' && !logged.has(item.id)));
  const rest = $derived(new Map(snapshot?.restDays.map(day => [day.id, day.notes])));
  const clubs = $derived(new Map(snapshot?.profile?.memberships?.map(club => [club.id, club.name])));
  const commitments = $derived(new Map(snapshot?.commitments.map(row => [row.id, row])));
  const choices = $derived(snapshot ? (model.clubChoices(snapshot, bounds.start, bounds.end) as Occurrence[])
    .filter(item => !hasBooking(model, snapshot!, item)).sort(compareBookings) : []);
  const options = $derived(snapshot?.clubOptions.filter(option => !option.end || option.end >= bounds.start) ?? []);

  async function reload() {
    try {
      const current = await model.load() as Snapshot;
      if (!snapshot || current.revision >= snapshot.revision) snapshot = current;
      if (failure === 'loadError') failure = undefined;
    } catch {
      failure = 'loadError';
    }
  }

  onMount(() => {
    const sync = () => { clock = new Date(); void reload(); };
    const openWeek = () => {
      const date = /^#week:(\d{4}-\d{2}-\d{2})$/.exec(window.location.hash)?.[1];
      if (date && model.isDate(date)) chooseWeek(date);
    };
    sync();
    openWeek();
    const events = ['sylar:local-change', 'sylar:cloud-change', 'focus'];
    for (const name of events) window.addEventListener(name, sync);
    window.addEventListener('hashchange', openWeek);
    const timer = window.setInterval(() => { clock = new Date(); }, 30000);
    return () => {
      window.clearInterval(timer);
      for (const name of events) window.removeEventListener(name, sync);
      window.removeEventListener('hashchange', openWeek);
    };
  });

  function dismiss() {
    panel = undefined;
    pending = undefined;
    failure = undefined;
    success = false;
  }

  function chooseWeek(date: string) {
    if (busy || !model.isDate(date)) return;
    dismiss();
    selection = model.monday(date);
  }

  function show(next: Panel) {
    dismiss();
    panel = next;
    timing = next.kind === 'move' ? next.item.planned.placement.kind : 'day';
    replacementSource = next.kind === 'replace' && next.item.replacement ? replacementValue(next.item.replacement) : 'new';
    void tick().then(() => {
      editor?.focus({ preventScroll: true });
      editor?.scrollIntoView({ block: 'nearest' });
    });
  }

  async function save(edit: Edit, accepted?: Finding) {
    if (busy) return;
    busy = true;
    failure = undefined;
    success = false;
    try {
      for (let attempt = 0; attempt < 3; attempt++) {
        const current = await model.load() as Snapshot;
        if (!snapshot || current.revision >= snapshot.revision) snapshot = current;
        const next = structuredClone(current);
        if (!edit(next, accepted)) {
          dismiss();
          return;
        }
        try {
          snapshot = await model.commit(next, current.revision) as Snapshot;
          window.dispatchEvent(new Event('sylar:local-change'));
          dismiss();
          success = true;
          return;
        } catch (error) {
          if (!(error instanceof Error) || error.message !== 'stale') throw error;
        }
      }
      throw new Error('changed');
    } catch (error) {
      if (error instanceof ReviewWarning) {
        pending = { edit, warning: error };
        void tick().then(() => {
          editor?.focus({ preventScroll: true });
          editor?.scrollIntoView({ block: 'nearest' });
        });
        return;
      }
      pending = undefined;
      failure = error instanceof Error && (error.message === 'changed' || error.message === 'invalid' || error.message === 'existingSlot')
        ? error.message : 'saveError';
    } finally {
      busy = false;
    }
  }

  function assertSchedule(current: Snapshot, proposal: Prescription, exclude: string[], accepted?: Finding) {
    const findings = warnings(model, current, proposal, exclude);
    if ((findings.rest || findings.overlaps.length) && JSON.stringify(accepted) !== JSON.stringify(findings)) {
      throw new ReviewWarning(findings, proposal);
    }
  }

  function currentBooking(current: Snapshot, prior: Occurrence) {
    const live = model.findOccurrence(current, prior.id) as Occurrence | undefined;
    if (!live || live.status !== prior.status || JSON.stringify(live.planned) !== JSON.stringify(prior.planned)
      || JSON.stringify(live.replacement) !== JSON.stringify(prior.replacement)
      || current.logs.some(log => log.sessionId === prior.id)) throw new Error('changed');
    return live;
  }

  function prescription(data: FormData, category: Category, placement: Placement): Prescription {
    const title = formText(data, 'title');
    const raw = formText(data, 'duration');
    const duration = raw ? Number(raw) : null;
    if (!title || title.length > 120 || (duration !== null && (!Number.isInteger(duration) || duration < 1 || duration > 1440))
      || !model.categories.includes(category)) throw new Error('invalid');
    return { title, category, activity: category, timezone, notes: '', duration, placement };
  }

  function replacementValue(replacement: Replacement) {
    return 'occurrenceId' in replacement ? 'booking/' + replacement.occurrenceId : 'log/' + replacement.logId;
  }

  function replacementTitle(state: Snapshot, replacement: Replacement) {
    if ('logId' in replacement) return state.logs.find(log => log.id === replacement.logId)?.title;
    return (model.findOccurrence(state, replacement.occurrenceId) as Occurrence | undefined)?.planned.title;
  }

  function replacementAvailable(state: Snapshot, original: string, source: string | null, logId: string | null) {
    const bookings = model.readOccurrences(state) as Occurrence[];
    return !bookings.some(item => {
      if (item.id === original || !item.replacement) return false;
      if ('logId' in item.replacement) {
        return item.replacement.logId === logId || Boolean(source
          && state.logs.find(log => log.id === (item.replacement as { logId: string }).logId)?.sessionId === source);
      }
      return item.replacement.occurrenceId === source;
    });
  }

  function replace(current: Snapshot, prior: Occurrence, input: { source: string; credit: boolean; id: string; planned?: Prescription }, accepted?: Finding) {
    currentBooking(current, prior);
    let replacement: Replacement;
    if (input.planned) {
      const newPlan = input.planned;
      if (!current.occurrences.some(item => item.id === input.id)) {
        assertSchedule(current, newPlan, input.credit ? [prior.id] : [], accepted);
        current.occurrences.push({
          id: input.id, original: newPlan, planned: newPlan, status: 'planned', priority: 'optional',
          commitmentId: null, planId: null,
        });
      }
      replacement = { occurrenceId: input.id };
    } else if (input.source.startsWith('booking/')) {
      const source = input.source.slice('booking/'.length);
      const item = model.retainOccurrence(current, source) as Occurrence | undefined;
      const log = current.logs.find(row => row.sessionId === source);
      if (!item || item.id === prior.id || item.status !== 'planned' || item.replacement
        || (input.credit && !replacementAvailable(current, prior.id, source, log?.id ?? null))) throw new Error('changed');
      replacement = { occurrenceId: source };
    } else {
      const log = current.logs.find(row => 'log/' + row.id === input.source);
      if (!log || log.sessionId === prior.id || log.outcome === 'skipped' || log.outcome === 'missed'
        || (input.credit && !replacementAvailable(current, prior.id, log.sessionId, log.id))) throw new Error('changed');
      replacement = { logId: log.id };
    }
    if (input.credit || prior.replacement) {
      updateBooking(model, current, prior.id, {
        replacement: input.credit ? replacement : undefined,
        ...(input.credit ? { status: 'planned', skipReason: undefined } : {}),
      });
    }
    return input.credit || Boolean(input.planned || prior.replacement);
  }

  function submit(event: SubmitEvent, action: Panel) {
    event.preventDefault();
    const data = new FormData(event.currentTarget as HTMLFormElement);
    try {
      if (action.kind === 'add') {
        const plan = prescription(data, formText(data, 'category') as Category, getPlacement(model, data));
        const count = plan.placement.kind === 'week' ? Number(formText(data, 'count')) : 1;
        const priority = formText(data, 'priority') as Priority;
        if (!Number.isInteger(count) || count < 1 || count > 20 || !model.priorities.includes(priority)) throw new Error('invalid');
        const ids = [action.id, ...Array.from({ length: count - 1 }, () => model.uid())];
        void save((next, accepted) => {
          if (next.occurrences.some(item => item.id === action.id)) return false;
          assertSchedule(next, plan, [], accepted);
          next.occurrences.push(...ids.map(id => ({
            id, commitmentId: null, planId: null, status: 'planned' as const, priority, original: plan, planned: plan,
          })));
          return true;
        });
      } else if (action.kind === 'move') {
        const planned = { ...action.item.planned, placement: getPlacement(model, data) };
        void save((next, accepted) => {
          currentBooking(next, action.item);
          assertSchedule(next, planned, [action.item.id], accepted);
          updateBooking(model, next, action.item.id, { planned });
          return true;
        });
      } else if (action.kind === 'skip' || action.kind === 'restore') {
        const skipReason = formText(data, 'reason');
        void save(next => {
          currentBooking(next, action.item);
          updateBooking(model, next, action.item.id, action.kind === 'skip'
            ? { status: 'skipped', skipReason, replacement: undefined }
            : { status: 'planned', skipReason: undefined });
          return true;
        });
      } else if (action.kind === 'rest') {
        const notes = formText(data, 'notes');
        const previous = rest.get(action.date);
        const remove = event.submitter?.getAttribute('value') === 'remove';
        void save(next => {
          if (next.restDays.find(day => day.id === action.date)?.notes !== previous) throw new Error('changed');
          next.restDays = next.restDays.filter(day => day.id !== action.date);
          if (!remove) next.restDays.push({ id: action.date, notes });
          return true;
        });
      } else if (action.kind === 'option') {
        const placement = getPlacement(model, data);
        const plan = prescription(data, 'combat-sports', placement);
        const mode = formText(data, 'mode');
        const membershipId = formText(data, 'club') || null;
        if (placement.kind === 'week' || (mode !== 'fixed' && mode !== 'choice')) throw new Error('invalid');
        const commitmentId = model.uid();
        void save((next, accepted) => {
          if (next.clubOptions.some(option => option.id === action.id)) return false;
          if (membershipId && !next.profile?.memberships?.some(club => club.id === membershipId)) throw new Error('changed');
          const existing = next.commitments.find(row => row.membershipId === membershipId
            && normalizedTitle(row.title) === normalizedTitle(plan.title));
          const option: ClubOption = {
            id: action.id, commitmentId: existing?.id ?? commitmentId, mode, priority: 'essential', prescription: plan, end: null,
          };
          if (next.clubOptions.some(other => sameTimetable(other, option))) throw new Error('existingSlot');
          if (mode === 'fixed' && !hasBooking(model, next, model.clubOccurrence(option, placement.date) as Occurrence)) {
            assertSchedule(next, plan, [], accepted);
          }
          if (!existing) next.commitments.push({ id: commitmentId, title: plan.title, membershipId });
          next.clubOptions.push(option);
          return true;
        });
      } else if (action.kind === 'end') {
        const end = formText(data, 'date');
        if (!model.isDate(end)) throw new Error('invalid');
        void save(next => {
          const live = next.clubOptions.find(row => row.id === action.id);
          if (!live || live.end !== action.option.end || (live.end && end > live.end)) throw new Error('changed');
          live.end = end;
          return true;
        });
      } else if (action.kind === 'replace') {
        const source = formText(data, 'source');
        const credit = formText(data, 'credit');
        if (!source || (credit !== 'yes' && credit !== 'no')) throw new Error('invalid');
        const planned = source === 'new' ? prescription(data, formText(data, 'category') as Category, getPlacement(model, data)) : undefined;
        void save((next, accepted) => replace(next, action.item, { source, id: action.id, credit: credit === 'yes', planned }, accepted));
      }
    } catch {
      failure = 'invalid';
    }
  }

  function chooseClass(item: Occurrence) {
    dismiss();
    void save((next, accepted) => {
      const current = (model.clubChoices(next, bounds.start, bounds.end) as Occurrence[]).find(row => row.id === item.id);
      if (!current || hasBooking(model, next, current)) return false;
      if (JSON.stringify(item.planned) !== JSON.stringify(current.planned)) throw new Error('changed');
      assertSchedule(next, current.planned, [], accepted);
      next.occurrences.push(current);
      return true;
    });
  }

  function optionClub(commitmentId: string | null) {
    const membershipId = commitmentId ? commitments.get(commitmentId)?.membershipId : null;
    return membershipId ? clubs.get(membershipId) : undefined;
  }

  function span(placement: Placement) {
    if (placement.kind === 'exact') return placement.time;
    if (placement.kind === 'window') return placement.start + '–' + placement.end;
    return placement.kind === 'week' ? t.flexible : t.day;
  }

  function description(plan: Prescription) {
    const placement = plan.placement;
    return [displayDate(placement.date, lang), span(placement), plan.duration === null ? '' : plan.duration + ' min']
      .filter(Boolean).join(' · ');
  }
</script>

{#snippet placementFields(date: string, initial?: Placement, recurring = false)}
  <div class="week-fields">
    <label>{recurring ? t.firstDate : t.date}<input name="date" type="date" min="1001-01-01" max="9998-12-31" value={date} required /></label>
    <label>{t.timing}
      <select name="timing" bind:value={timing}>
        <option value="day">{t.timingModes.day}</option>
        <option value="exact">{t.timingModes.exact}</option>
        <option value="window">{t.timingModes.window}</option>
        {#if !recurring}<option value="week">{t.timingModes.week}</option>{/if}
      </select>
    </label>
  </div>
  {#if timing === 'exact'}
    <label>{t.time}<input name="time" type="time" value={initial?.kind === 'exact' ? initial.time : ''} required /></label>
  {:else if timing === 'window'}
    <div class="week-fields">
      <label>{t.windowStart}<input name="start" type="time" value={initial?.kind === 'window' ? initial.start : ''} required /></label>
      <label>{t.windowEnd}<input name="end" type="time" value={initial?.kind === 'window' ? initial.end : ''} required /></label>
    </div>
  {/if}
{/snippet}

{#snippet activityFields(date: string, recurring = false)}
  <label>{t.title}<input name="title" required maxlength="120" /></label>
  {#if !recurring}
    <label>{t.category}
      <select name="category">
        {#each model.categories as category}
          <option value={category} selected={category === 'other'}>{training.category[category as Category]}</option>
        {/each}
      </select>
    </label>
  {/if}
  {@render placementFields(date, undefined, recurring)}
  <label>{t.minutes}<input name="duration" type="number" min="1" max="1440" /></label>
{/snippet}

{#snippet booking(item: Occurrence)}
  {@const log = logged.get(item.id)}
  {@const club = optionClub(item.commitmentId)}
  {@const queued = snapshot?.plans.some(plan => plan.id === item.planId && plan.status === 'upcoming')}
  <li class="week-booking">
    <a href={queued ? '#plan' : occurrenceHash(item.id)}>
      <span class="week-booking-time">{item.planned.placement.kind === 'week' ? (log ? t.recorded : t.pending) : span(item.planned.placement)}</span>
      <strong>{item.planned.title}</strong>
      <small>{[club, item.planned.duration === null ? '' : item.planned.duration + ' min',
        item.priority ? t.priorities[item.priority] : ''].filter(Boolean).join(' · ')}</small>
    </a>
    {#if queued}
      <small>{planCopy[lang].upcoming}</small>
    {:else if log}
      <small>{training.outcome[log.outcome ?? 'completed']}</small>
    {:else if item.replacement && snapshot}
      <small>{t.credited} · {replacementTitle(snapshot, item.replacement) ?? t.replacementMissing}</small>
    {:else if item.status === 'skipped'}
      <small>{t.skipped}{item.skipReason ? ' · ' + item.skipReason : ''}</small>
    {/if}
    {#if !log && !queued}
      <details class="week-actions">
        <summary>{t.changes}</summary>
        {#if item.status === 'skipped'}
          <button type="button" onclick={() => show({ kind: 'restore', id: item.id, item })}>{t.restore}</button>
        {:else}
          <button type="button" onclick={() => show({ kind: 'move', id: item.id, item })}>{t.move}</button>
          <button type="button" onclick={() => show({ kind: 'skip', id: item.id, item })}>{t.skip}</button>
        {/if}
        <button type="button" onclick={() => show({ kind: 'replace', id: model.uid(), item })}>{item.replacement ? t.reviewReplacement : t.replace}</button>
        {#if item.status === 'planned' && !item.replacement && !item.legacy && !item.projected && !item.commitmentId
          && item.planned.placement.kind !== 'week' && item.planned.placement.date >= today}
          <a class="button" href={'#ai:replace:' + item.id}>{workspaceCopy[lang].replace}</a>
        {/if}
      </details>
    {/if}
  </li>
{/snippet}

<div class="account-week">
  <header class="week-header">
    <div>
      <h1>{t.week}</h1>
      <p>{displayDate(weekStart, lang, { weekday: undefined, year: 'numeric' })} – {displayDate(bounds.end, lang, { weekday: undefined, year: 'numeric' })}</p>
    </div>
    <div class="week-nav">
      <button type="button" aria-label={t.previous} disabled={busy || weekStart <= '1001-01-08'} onclick={() => chooseWeek(model.shift(weekStart, -7))}>‹</button>
      <button type="button" disabled={busy} onclick={() => chooseWeek(today)}>{t.current}</button>
      <button type="button" aria-label={t.next} disabled={busy || weekStart >= '9998-12-24'} onclick={() => chooseWeek(model.shift(weekStart, 7))}>›</button>
      <label class="week-jump">{t.jump}
        <input type="date" min="1001-01-01" max="9998-12-31" value={weekStart} disabled={busy}
          onchange={event => chooseWeek(event.currentTarget.value)} />
      </label>
    </div>
  </header>
  {#if !snapshot && !failure}<p role="status">{t.loading}</p>{/if}
  {#if failure}<p class="week-error" role="alert">{t[failure]}</p>{/if}
  {#if success}<p class="week-success" role="status">{t.saved}</p>{/if}
  {#if snapshot}
    <div class="week-toolbar">
      <button class="week-primary" type="button" onclick={() => show({ kind: 'add', id: model.uid(), date: model.inRange(today, bounds.start, bounds.end) ? today : weekStart })}>{t.schedule}</button>
      <button type="button" onclick={() => { if (timetable) timetable.open = true; timetable?.scrollIntoView({ block: 'nearest' }); }}>{t.timetable}</button>
      <a class="button" href="#ai:week">{workspaceCopy[lang].week}</a>
    </div>

    {#if panel || pending}
      <section class="week-editor" bind:this={editor} tabindex="-1">
        {#if pending}
          <h2>{t.warning}</h2>
          <p>{t.proposed} · {pending.warning.proposal.title} · {description(pending.warning.proposal)}</p>
          {#if panel?.kind === 'move'}
            <p>{t.original} · {description(panel.item.planned)}</p>
          {/if}
          <ul>
            {#if pending.warning.findings.rest}<li>{t.restWarning}</li>{/if}
            {#each pending.warning.findings.overlaps as clash (clash.id)}
              <li>{clash.overlap > 0 ? t.overlap(clash.title, Math.round(clash.overlap)) : t.sameTime(clash.title)}</li>
            {/each}
          </ul>
          <div class="week-toolbar">
            <button class="week-primary" type="button" disabled={busy} onclick={() => pending && save(pending.edit, pending.warning.findings)}>{t.saveAnyway}</button>
            <button type="button" disabled={busy} onclick={() => { pending = undefined; }}>{t.cancel}</button>
            {#if panel?.kind === 'move'}<button type="button" disabled={busy} onclick={dismiss}>{t.keepOriginal}</button>{/if}
          </div>
        {/if}
        {#if panel}
          {@const action = panel}
          {#key panel}
            <form onsubmit={event => submit(event, action)} hidden={Boolean(pending)}>
              <fieldset disabled={busy}>
                <legend>{action.kind === 'add' ? t.schedule : action.kind === 'option' ? t.addOption
                  : action.kind === 'rest' ? t.rest : action.kind === 'end' ? t.endRule : t[action.kind]}</legend>
                {#if action.kind === 'add'}
                  {@render activityFields(action.date)}
                  {#if timing === 'week'}
                    <label>{t.weeklyCount}<input name="count" type="number" min="1" max="20" value="1" required /></label>
                  {/if}
                  <label>{t.priority}<select name="priority">
                    {#each model.priorities as priority}
                      <option value={priority} selected={priority === 'essential'}>{t.priorities[priority as Priority]}</option>
                    {/each}
                  </select></label>
                {:else if action.kind === 'move'}
                  <p>{action.item.planned.title} · {t.original} · {description(action.item.planned)}</p>
                  {@render placementFields(action.item.planned.placement.date, action.item.planned.placement)}
                {:else if action.kind === 'skip' || action.kind === 'restore'}
                  <p>{action.item.planned.title} · {description(action.item.planned)}</p>
                  {#if action.kind === 'skip'}<label>{t.reason}<input name="reason" maxlength="400" /></label>{/if}
                {:else if action.kind === 'rest'}
                  <p>{displayDate(action.date, lang)}</p>
                  <label>{t.notes}<input name="notes" maxlength="400" value={rest.get(action.date) ?? ''} /></label>
                {:else if action.kind === 'option'}
                  {@render activityFields(action.date, true)}
                  <div class="week-fields">
                    <label>{t.club}<select name="club">
                      <option value="">{t.noClub}</option>
                      {#each clubs as [id, name] (id)}<option value={id}>{name}</option>{/each}
                    </select></label>
                    <label>{t.recurrenceMode}<select name="mode">
                      <option value="choice">{t.choice}</option>
                      <option value="fixed">{t.fixed}</option>
                    </select></label>
                  </div>
                {:else if action.kind === 'end'}
                  <p>{action.option.prescription.title}</p>
                  <label>{t.lastDate}<input type="date" name="date" max={action.option.end ?? undefined}
                    value={action.option.end ?? model.shift(weekStart, 6)} required /></label>
                  <p>{t.endHelp}</p>
                {:else if action.kind === 'replace'}
                  <p>{t.original} · {action.item.planned.title} · {description(action.item.planned)}</p>
                  <label>{t.chooseReplacement}<select name="source" bind:value={replacementSource}>
                    <option value="new">{t.newActivity}</option>
                    <optgroup label={t.expected}>
                      {#each entries.filter(item => item.id !== action.item.id && item.status === 'planned'
                        && !logged.has(item.id) && !item.replacement) as item (item.id)}
                        <option value={'booking/' + item.id}>{item.planned.title} · {description(item.planned)}</option>
                      {/each}
                      {#if action.item.replacement && 'occurrenceId' in action.item.replacement
                        && !entries.some(item => item.id === (action.item.replacement as { occurrenceId: string }).occurrenceId && !logged.has(item.id))}
                        <option value={replacementValue(action.item.replacement)}>{replacementTitle(snapshot, action.item.replacement) ?? t.replacementMissing}</option>
                      {/if}
                    </optgroup>
                    <optgroup label={t.recorded}>
                      {#each snapshot.logs.filter(log => log.sessionId !== action.item.id && log.outcome !== 'skipped'
                        && log.outcome !== 'missed').sort((a, b) => b.date.localeCompare(a.date)) as log (log.id)}
                        <option value={'log/' + log.id}>{log.title} · {displayDate(log.date, lang)}</option>
                      {/each}
                    </optgroup>
                  </select></label>
                  {#if replacementSource === 'new'}
                    {@render activityFields(action.item.planned.placement.date)}
                  {/if}
                  <label>{t.credit}<select name="credit" required>
                    <option value="" selected={!action.item.replacement}>{t.selectCredit}</option>
                    <option value="yes" selected={Boolean(action.item.replacement)}>{t.creditYes}</option>
                    <option value="no">{t.creditNo}</option>
                  </select></label>
                {/if}
                <div class="week-toolbar">
                  <button type="submit" class="week-primary">{t.save}</button>
                  {#if action.kind === 'rest' && rest.has(action.date)}
                    <button type="submit" value="remove">{t.removeRest}</button>
                  {/if}
                  <button type="button" onclick={dismiss}>{t.cancel}</button>
                </div>
              </fieldset>
            </form>
          {/key}
        {/if}
      </section>
    {/if}

    {#if review}{@render review(weekStart)}{/if}

    {#if flexible.length}
      <section class="week-flexible">
        <h2>{t.flexible}</h2>
        <ul>{#each flexible as item (item.id)}{@render booking(item)}{/each}</ul>
      </section>
    {/if}

    <div class="week-days">
      {#each days as date (date)}
        {@const plans = entries.filter(item => item.planned.placement.kind === 'week'
          ? logged.get(item.id)?.date === date : item.planned.placement.date === date)}
        {@const extras = detachedLogs.filter(log => log.date === date)}
        {@const planRest = snapshot && planRestOn(snapshot.plans, date)}
        <section class:week-today={date === today} class="week-day" aria-current={date === today ? 'date' : undefined}>
          <header><h2>{displayDate(date, lang, { month: undefined })}</h2></header>
          {#if plans.length}
            <ul>{#each plans as item (item.id)}{@render booking(item)}{/each}</ul>
          {:else if !rest.has(date) && !planRest && !extras.length}
            <p class="week-empty">{t.empty}</p>
          {/if}
          {#if extras.length}
            <ul>
              {#each extras as log (log.id)}
                <li class="week-booking">
                  <strong>{log.title}</strong>
                  <small>{training.outcome[log.outcome ?? 'completed']}{log.duration === null ? '' : ' · ' + log.duration + ' min'}</small>
                </li>
              {/each}
            </ul>
          {/if}
          {#if rest.has(date)}
            <p class="week-rest">{t.rest}{rest.get(date) ? ' · ' + rest.get(date) : ''}</p>
          {:else if planRest}
            <p class="week-rest">{campCopy[lang].restDates} · <a href={'#plan:' + planRest.id}>{planRest.title}</a></p>
          {/if}
          <div class="week-day-actions">
            <button type="button" onclick={() => show({ kind: 'add', id: model.uid(), date })}>{t.schedule}</button>
            <button type="button" onclick={() => show({ kind: 'rest', id: model.uid(), date })}>{rest.has(date) ? t.rest : t.addRest}</button>
          </div>
        </section>
      {/each}
    </div>

    <details class="week-timetable" bind:this={timetable}>
      <summary>{t.timetable}</summary>
      <div class="week-toolbar">
        <button type="button" onclick={() => show({ kind: 'option', id: model.uid(), date: model.inRange(today, bounds.start, bounds.end) ? today : weekStart })}>{t.addOption}</button>
        <a href="#profile">{t.haveMemberships}</a>
      </div>
      {#if !options.length}
        <p>{t.noOptions}</p>
      {:else}
        {#if choices.length}
          <ul class="week-options">
            {#each choices as item (item.id)}
              <li>
                <div><strong>{item.planned.title}</strong><span>{[optionClub(item.commitmentId), description(item.planned)].filter(Boolean).join(' · ')}</span></div>
                <button type="button" disabled={busy} onclick={() => chooseClass(item)}>{t.choose}</button>
              </li>
            {/each}
          </ul>
        {:else}
          <p>{t.noChoices}</p>
        {/if}
        <h2>{t.recurrence}</h2>
        <ul class="week-options">
          {#each options as option (option.id)}
            <li>
              <div><strong>{option.prescription.title}</strong>
                <span>{[optionClub(option.commitmentId), option.mode === 'fixed' ? t.fixed : t.choice, description(option.prescription)].filter(Boolean).join(' · ')}</span>
                {#if option.end}<span>{t.lastDate} · {displayDate(option.end, lang)}</span>{/if}
              </div>
              <button type="button" onclick={() => show({ kind: 'end', id: option.id, option })}>{t.endRule}</button>
            </li>
          {/each}
        </ul>
      {/if}
    </details>
  {/if}
</div>
