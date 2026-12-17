<script lang="ts">
  import type { Locale } from '../shell';
  import { formText, normalizedTitle, samePlacement } from '../calendar/schedule';
  import type { Handbook } from '../ai/contract';
  import { displayDate, type Occurrence, type Planner, type Snapshot } from '../training/planner';
  import { templatePrescription } from '../training/workout';
  import { planCopy } from './copy';
  import { campCopy } from './camp-copy';
  import type { Competition, DraftWorkout, ManualProposal } from './types';
  import WorkoutFields from './WorkoutFields.svelte';

  let { model, lang, snapshot, proposal, today, update, saveTemplate, review, discard }: {
    model: Planner; lang: Locale; snapshot: Snapshot; proposal: ManualProposal; today: string;
    update: (proposal: ManualProposal) => Promise<boolean>;
    saveTemplate: (template: Snapshot['templates'][number]) => Promise<boolean>;
    review: (replaceId?: string) => void; discard: () => void;
  } = $props();
  const t = $derived(planCopy[lang]);
  const camp = $derived(campCopy[lang]);
  const date = (value: string) => displayDate(value, lang);
  let selectedWeek = $state('');
  let workout = $state.raw<DraftWorkout | 'new'>();
  let phaseOpen = $state(false);
  let phaseStart = $state('');
  let copyOpen = $state(false);
  let copies = $state.raw<{ rows: DraftWorkout[]; classes: Occurrence[]; skipped: number; week: string }>();
  let message = $state('');
  let addCamp = $state(false);
  let statusOverride = $state<Competition['dateStatus']>();
  const week = $derived(selectedWeek || model.monday(proposal.start < today && today <= proposal.end ? today : proposal.start));
  const sunday = $derived(model.shift(week, 6));
  const defaultDate = $derived([week, today, proposal.start].sort().at(-1)!);
  const weekEntry = $derived(proposal.weeks.find(row => model.monday(row.start) === week));
  const phaseEntry = $derived(proposal.phases?.find(row => row.start === phaseStart));
  const weekWorkouts = $derived(proposal.workouts.filter(row => model.inRange(row.planned.placement.date, week, sunday))
    .sort((a, b) => a.planned.placement.date.localeCompare(b.planned.placement.date)));
  const selectedClasses = $derived(new Set(proposal.classOccurrenceIds ?? []));
  const outgoing = $derived(snapshot.plans.find(plan => plan.status === 'active' && proposal.start >= plan.start && proposal.start <= plan.end));
  const guideFields = ['description', 'strategy', 'rationale', 'outcome', 'progression', 'recovery', 'considerations', 'equipment'] as const;

  function clubs(start: string) {
    const end = model.shift(start, 6);
    return (model.readOccurrences(snapshot, { start, end }) as Occurrence[]).filter(row => row.status === 'planned'
      && !row.planId && (row.commitmentId || row.planned.activity === 'club')
      && model.inRange(row.planned.placement.date, start, end));
  }

  const classes = $derived(clubs(week).filter(row => model.inRange(row.planned.placement.date, proposal.start, proposal.end)));

  function details(event: SubmitEvent) {
    event.preventDefault();
    const form = new FormData(event.currentTarget as HTMLFormElement);
    const title = formText(form, 'title');
    const start = formText(form, 'start');
    const end = formText(form, 'end');
    if (!title || !model.isDate(start) || !model.isDate(end) || start > end || end < today) {
      message = t.errors.dates;
      return;
    }
    if ([...proposal.phases ?? [], ...proposal.weeks].some(row => row.start < start || row.end > end)) {
      message = t.errors.phases;
      return;
    }
    let competition = proposal.competition;
    if (competition || addCamp) {
      const date = formText(form, 'competitionDate');
      const discipline = formText(form, 'discipline');
      const dateStatus = formText(form, 'dateStatus') as Competition['dateStatus'];
      if (!discipline || !model.isDate(date) || !model.inRange(date, start, end)
        || (date < today && date !== competition?.date)) {
        message = camp.dateError;
        return;
      }
      const oldDate = competition?.date;
      competition = { ...competition, date, discipline, dateStatus };
      if (date !== oldDate) delete competition.weighInDate;
    }
    const handbook = Object.fromEntries(guideFields.map(key => [key, key === 'equipment'
      ? formText(form, key).split('\n').map(row => row.trim()).filter(Boolean).slice(0, 40)
      : formText(form, key)])) as Handbook;
    selectedWeek = '';
    message = '';
    void update({ ...proposal, title, start, end, goal: formText(form, 'goal'), handbook, competition,
      restDates: proposal.restDates?.filter(day => model.inRange(day, start, end)),
      weeklyTargets: proposal.weeklyTargets?.filter(row => row.weekStart <= end && model.shift(row.weekStart, 6) >= start) })
      .then(saved => { if (saved) statusOverride = undefined; });
  }

  function addPhase(event: SubmitEvent) {
    event.preventDefault();
    const form = new FormData(event.currentTarget as HTMLFormElement);
    const name = formText(form, 'name');
    const start = formText(form, 'start');
    const end = formText(form, 'end');
    const phases = (proposal.phases ?? []).filter(row => row !== phaseEntry);
    if (!name || !model.inRange(start, proposal.start, proposal.end) || !model.inRange(end, start, proposal.end)
      || phases.some(row => row.start <= end && start <= row.end)) {
      message = t.errors.phases;
      return;
    }
    message = '';
    void update({ ...proposal, phases: [...phases, { name, start, end }]
      .sort((a, b) => a.start.localeCompare(b.start)) }).then(saved => { if (saved) phaseOpen = false; });
  }

  function focus(event: SubmitEvent) {
    event.preventDefault();
    const form = new FormData(event.currentTarget as HTMLFormElement);
    const start = week < proposal.start ? proposal.start : week;
    const end = sunday > proposal.end ? proposal.end : sunday;
    const focus = formText(form, 'focus');
    const priorities = formText(form, 'priorities').split('\n').map(row => row.trim()).filter(Boolean).slice(0, 10);
    const weeks = proposal.weeks.filter(row => row !== weekEntry);
    if (focus || priorities.length) weeks.push({ start, end, focus, priorities });
    void update({ ...proposal, weeks: weeks.sort((a, b) => a.start.localeCompare(b.start)) });
  }

  function saveWorkouts(rows: DraftWorkout[]) {
    const ids = new Set(rows.map(row => row.id));
    return update({ ...proposal, workouts: [...proposal.workouts.filter(row => !ids.has(row.id)), ...rows] });
  }

  function previewCopy(event: SubmitEvent) {
    event.preventDefault();
    const destination = formText(new FormData(event.currentTarget as HTMLFormElement), 'destination');
    if (!model.isDate(destination)) return;
    const target = model.monday(destination);
    const dates = model.range(target, model.shift(target, 6));
    if (!model.isDate(target) || target === week || !dates.some(day => model.inRange(day, defaultDate, proposal.end))) {
      message = t.errors.workoutDates;
      return;
    }
    let skipped = 0;
    const rows = weekWorkouts.flatMap(row => {
      const original = row.planned.placement;
      const offset = model.range(week, original.date).length - 1;
      const placement = { ...original, date: dates[offset] };
      if (original.kind === 'week' ? model.shift(placement.date, 6) < defaultDate
        : !model.inRange(placement.date, defaultDate, proposal.end)) return [];
      if (proposal.workouts.some(existing => normalizedTitle(existing.planned.title) === normalizedTitle(row.planned.title)
        && samePlacement(existing.planned.placement, placement))) {
        skipped++;
        return [];
      }
      return [{ ...row, id: model.uid(), planned: { ...row.planned, placement } }];
    });
    const commitments = new Set(classes.filter(row => selectedClasses.has(row.id)).map(row => row.commitmentId).filter(Boolean));
    const references = clubs(target).filter(row => row.commitmentId && commitments.has(row.commitmentId)
      && model.inRange(row.planned.placement.date, proposal.start, proposal.end));
    message = '';
    copies = { rows, classes: references, skipped, week: target };
  }

  async function applyCopy() {
    if (!copies) return;
    const { rows, classes, week: target } = copies;
    if (await update({ ...proposal, workouts: [...proposal.workouts, ...rows],
      classOccurrenceIds: [...new Set([...selectedClasses, ...classes.map(row => row.id)])] })) {
      selectedWeek = target;
      copies = undefined;
      copyOpen = false;
    }
  }
</script>

<div class="plan-stack">
  <article class="studio-card plan-stack">
    <h2>{proposal.title}</h2>
    <form class="plan-stack" onsubmit={details}>
      <label>{t.name}<input name="title" value={proposal.title} required maxlength="120" /></label>
      <label>{t.goal}<textarea name="goal" maxlength="2000" rows="2" required value={proposal.goal ?? ''}></textarea></label>
      <div class="plan-fields">
        <label>{t.start}<input type="date" name="start" value={proposal.start} required /></label>
        <label>{t.end}<input type="date" name="end" value={proposal.end} required /></label>
      </div>
      {#if !proposal.competition}
        <label class="plan-check"><input type="checkbox" bind:checked={addCamp} /> {camp.camp}</label>
      {/if}
      {#if proposal.competition || addCamp}
        <div class="plan-fields">
          <label>{camp.discipline}<input name="discipline" required maxlength="120" value={proposal.competition?.discipline ?? ''} /></label>
          <label>{camp.date}<input name="competitionDate" type="date" required value={proposal.competition?.date ?? ''}
            oninput={event => {statusOverride = event.currentTarget.value === proposal.competition?.date ? undefined : 'estimated';}} /></label>
          <label>{camp.dateStatus}<select name="dateStatus" value={statusOverride ?? proposal.competition?.dateStatus ?? 'estimated'}
            onchange={event => {statusOverride = event.currentTarget.value as Competition['dateStatus'];}}>
            <option value="estimated">{camp.estimated}</option><option value="confirmed">{camp.confirmed}</option>
          </select></label>
        </div>
      {/if}
      <details>
        <summary>{t.handbook}</summary>
        <div class="plan-stack">
          {#each guideFields as key}
            <label>{t[key]}<textarea name={key} maxlength={key === 'equipment' ? 4800 : 2000} rows="2"
              value={key === 'equipment' ? proposal.handbook?.equipment.join('\n') ?? '' : proposal.handbook?.[key] ?? ''}></textarea></label>
          {/each}
        </div>
      </details>
      <button>{t.save}</button>
    </form>
  </article>

  <article class="studio-card plan-stack">
    <h2>{t.phases}</h2>
    {#each proposal.phases ?? [] as phase (phase.start)}
      <div class="plan-row">
        <p><strong>{phase.name}</strong><br />{date(phase.start)} – {date(phase.end)}</p>
        <div class="plan-actions">
          <button type="button" onclick={() => { phaseStart = phase.start; phaseOpen = true; }}>{t.editPhase}</button>
          <button type="button" onclick={() => void update({ ...proposal, phases: proposal.phases?.filter(row => row !== phase) })}>{t.remove}</button>
        </div>
      </div>
    {/each}
    {#if phaseOpen}
      <form class="plan-stack" onsubmit={addPhase}>
        <label>{t.phaseName}<input name="name" maxlength="120" required value={phaseEntry?.name ?? ''} /></label>
        <div class="plan-fields">
          <label>{t.start}<input name="start" type="date" min={proposal.start} max={proposal.end} required value={phaseEntry?.start ?? ''} /></label>
          <label>{t.end}<input name="end" type="date" min={proposal.start} max={proposal.end} required value={phaseEntry?.end ?? ''} /></label>
        </div>
        <div class="plan-actions"><button>{phaseEntry ? t.editPhase : t.addPhase}</button><button type="button" onclick={() => { phaseOpen = false; }}>{t.close}</button></div>
      </form>
    {:else}<button type="button" onclick={() => { phaseStart = ''; phaseOpen = true; }}>{t.addPhase}</button>{/if}
  </article>

  <article class="studio-card plan-stack">
    <h2>{t.weeks}</h2>
    <div class="plan-actions">
      <button type="button" aria-label={t.previous} disabled={week <= model.monday(proposal.start)}
        onclick={() => { selectedWeek = model.shift(week, -7); workout = undefined; }}>←</button>
      <label>{t.date}<input aria-label={t.weeks} type="date" min={proposal.start} max={proposal.end}
        value={week < proposal.start ? proposal.start : week} onchange={event => {
          if (model.inRange(event.currentTarget.value, proposal.start, proposal.end)) selectedWeek = model.monday(event.currentTarget.value);
        }} /></label>
      <button type="button" aria-label={t.next} disabled={sunday >= proposal.end}
        onclick={() => { selectedWeek = model.shift(week, 7); workout = undefined; }}>→</button>
    </div>
    {#key week}
      <form class="plan-stack" onsubmit={focus}>
        <label>{t.focus}<input name="focus" maxlength="400" value={weekEntry?.focus ?? ''} /></label>
        <label>{t.priorities}<textarea name="priorities" rows="2" maxlength="4000" value={weekEntry?.priorities.join('\n') ?? ''}></textarea></label>
        <button>{t.saveFocus}</button>
      </form>
    {/key}
    <h3>{t.workouts}</h3>
    {#each weekWorkouts as row (row.id)}
      <div class="plan-stack plan-list-row">
        <p><strong>{row.planned.title}</strong><br />{date(row.planned.placement.date)} · {t[row.priority]}</p>
        <div class="plan-actions">
          <button type="button" onclick={() => { workout = row; }}>{t.editWorkout}</button>
          <button type="button" onclick={() => { workout = { ...row, id: model.uid() }; }}>{t.duplicate}</button>
          <button type="button" onclick={async () => {
            if (await saveTemplate({ id: model.uid(), prescription: templatePrescription(row.planned, row.planned.category, row.planned.steps ?? []) })) {
              message = t.templateSaved;
            }
          }}>{t.saveTemplate}</button>
          <button type="button" onclick={() => void update({ ...proposal, workouts: proposal.workouts.filter(item => item.id !== row.id) })}>{t.remove}</button>
        </div>
      </div>
    {:else}<p>{t.noWorkouts}</p>{/each}
    {#if workout}
      {#key workout}
        <WorkoutFields {model} {lang} {snapshot} bounds={proposal} {defaultDate} workout={workout === 'new' ? undefined : workout}
          save={saveWorkouts} close={() => { workout = undefined; }} />
      {/key}
    {:else}
      <button type="button" disabled={defaultDate > sunday || defaultDate > proposal.end} onclick={() => { workout = 'new'; }}>{t.addWorkout}</button>
    {/if}
    <h3>{t.classTitle}</h3>
    {#if classes.length}<p>{t.classesHelp}</p>{:else}<p>{t.noClasses}</p>{/if}
    {#each classes as row (row.id)}
      <label class="plan-check"><input type="checkbox" checked={selectedClasses.has(row.id)} onchange={event => {
        const ids = new Set(selectedClasses);
        if (event.currentTarget.checked) ids.add(row.id); else ids.delete(row.id);
        void update({ ...proposal, classOccurrenceIds: [...ids] });
      }} /> {row.planned.title} · {date(row.planned.placement.date)}</label>
    {/each}
    {#if copyOpen}
      <form class="plan-stack" onsubmit={previewCopy}>
        <label>{t.destination}<input name="destination" type="date" min={today} max={proposal.end} required /></label>
        <button>{t.copyReview}</button>
      </form>
      {#if copies}
        <p>{date(copies.week)} · {t.workouts} {copies.rows.length} · {t.duplicateCount} {copies.skipped}</p>
        {#each copies.rows as row (row.id)}<p>{row.planned.title} · {date(row.planned.placement.date)}</p>{/each}
        {#each copies.classes as row (row.id)}<p>{row.planned.title} · {date(row.planned.placement.date)} · {t.duplicateCount}</p>{/each}
        <button type="button" onclick={applyCopy}>{t.confirmCopy}</button>
      {/if}
    {:else}<button type="button" onclick={() => { copyOpen = true; }}>{t.copyWeek}</button>{/if}
  </article>
  {#if message}<p role="status">{message}</p>{/if}
  <div class="plan-actions">
    <button class="studio-primary" type="button" onclick={() => review()}>{t.reviewDraft}</button>
    {#if outgoing && proposal.source?.mode !== 'revise'}
      <button type="button" onclick={() => review(outgoing.id)}>{t.newIdentity}</button>
    {/if}
    <button type="button" onclick={discard}>{t.discard}</button>
  </div>
</div>
