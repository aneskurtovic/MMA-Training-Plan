
<script lang="ts">
  import type {Locale} from '../shell';
  import type {DraftWorkout} from '../plans/types';
  import {displayDate, type Occurrence} from '../training/planner';
  import {activationCopy} from './activation-copy';
  import AiDraftWorkout from './AiDraftWorkout.svelte';
  import {workspaceCopy} from './workspace-copy';
  import type {Review} from './workspace-review';
  import type {WorkspaceSnapshot} from './workspace-request';
  import type {AiDraft, BookingEdit, Operation, Suggestion} from './workspace-types';

  let {draft, review, snapshot, classes, busy, lang, onInclude, onMap, onEdit, onSaveWorkout, onSuggestion}: {
    draft: AiDraft; review: Review; snapshot: WorkspaceSnapshot; classes: Occurrence[]; busy: boolean; lang: Locale;
    onInclude: (id: string, include: boolean) => void; onMap: (kind: 'places' | 'classes', label: string, value: string | null) => void;
    onEdit: (id: string, edit: BookingEdit) => void; onSaveWorkout: (workout: DraftWorkout) => void;
    onSuggestion: (id: string, suggestion: Suggestion | 'decline' | 'undo') => void;
  } = $props();
  const t = $derived(workspaceCopy[lang]);
  const labels = $derived(activationCopy[lang]);
  const program = $derived(review.full?.program);
  const prior = $derived(snapshot.plans.find(row => row.id === review.full?.scope.planId));
  const selected = $derived(program?.workouts.filter(row => !draft.proposal.excluded.includes(row.id)) ?? []);
  const flexible = $derived(selected.filter(row => row.planned.placement.kind === 'week'));
  const included = (id: string) => !draft.proposal.excluded.includes(id);
  const nice = (day: string) => displayDate(day, lang);
  const operation = (row: Operation) => ({replace: t.replaceOp, add: t.addOp, remove: t.removeOp, selectClass: t.classOp})[row.op];
  const applied = (id: string) => Object.hasOwn(draft.proposal.profileDecisions, id);
  const declined = (id: string) => !included('suggestion:' + id.split(':', 1)[0]);
  const suggestionTitle = (row: Suggestion) => ({'equipment.add': t.equipment, preferredRestDay: t.rest, travel: t.travel})[row.field];

  function suggestion(event: SubmitEvent, id: string, row: Suggestion) {
    event.preventDefault();
    const data = new FormData(event.currentTarget as HTMLFormElement);
    const value = String(data.get('value'));
    onSuggestion(id, row.scope === 'temporary' ? {...row, value, start: String(data.get('start')), end: String(data.get('end'))}
      : {...row, value});
  }
</script>

{#if review.mappings.length}
  <section class="draft-card">
    <h2>{t.mapping}</h2>
    <div class="draft-fields">
      {#each review.mappings as item (item.kind + ':' + item.label)}
        <label>{item.label}
          <select aria-label={item.label} value={item.value === undefined ? 'unmapped' : item.value ?? ''} disabled={busy}
            onchange={(event) => onMap(item.kind, item.label, event.currentTarget.value || null)}>
            {#if item.value === undefined}<option value="unmapped" disabled>{t.choose}</option>{/if}
            <option value="">{t.noLocation}</option>
            {#if item.kind === 'places'}
              {#each snapshot.locations as row (row.id)}<option value={row.id}>{row.name}</option>{/each}
            {:else}
              {#each classes as row (row.id)}<option value={row.id}>{row.planned.title} · {nice(row.planned.placement.date)}</option>{/each}
            {/if}
          </select>
        </label>
      {/each}
    </div>
  </section>
{/if}
{#if review.full}
  <section class="draft-card">
    <h2>{program?.title ?? t.priorScope}</h2>
    <p>{nice(program?.start ?? review.full.scope.start)} – {nice(program?.end ?? review.full.scope.end)} · {review.full.scope.timezone}</p>
    {#if program}
      <p>{program.goal}</p>
      {#if prior && review.full.scope.intent === 'remaining'}
        <details open><summary>{t.before} · {prior.title}</summary>
          <p>{nice(prior.start)} – {nice(prior.end)}{prior.goal ? ' · ' + prior.goal : ''}</p>
          {#each prior.phases ?? [] as phase}<p>{phase.name} · {nice(phase.start)} – {nice(phase.end)}</p>{/each}
          <p>{t.priorScope} · {nice(review.full.scope.start)} – {nice(review.full.scope.end)}</p>
        </details>
      {/if}
      {#if program.competition}
        <p>{program.competition.discipline} · {nice(program.competition.date)} · {t[program.competition.dateStatus]}</p>
      {/if}
      <dl class="draft-stat">
        <div><dt>{t.total}</dt><dd>{selected.length}</dd></div>
        <div><dt>{t.days}</dt><dd>{new Set(selected.filter(row => row.planned.placement.kind !== 'week').map(row => row.planned.placement.date)).size}</dd></div>
        <div><dt>{t.flexible}</dt><dd>{flexible.length}</dd></div>
        <div><dt>{t.timeMinutes}</dt><dd>{selected.reduce((sum, row) => sum + (row.planned.duration ?? 0), 0)}</dd></div>
      </dl>
      <details>
        <summary>{t.guide}</summary>
        {#if program.handbook}
          <dl>
            {#each Object.entries(program.handbook) as [field, value]}
              {#if value.length}<dt>{labels.handbook[field as keyof typeof labels.handbook]}</dt><dd>{Array.isArray(value) ? value.join(', ') : value}</dd>{/if}
            {/each}
          </dl>
        {/if}
        {#if program.phases?.length}
          <h3>{t.phase}</h3>
          <ul>{#each program.phases as phase}<li>{phase.name} · {nice(phase.start)} – {nice(phase.end)}</li>{/each}</ul>
        {/if}
      </details>
      {#if program.classOccurrenceIds?.length}
        <details>
          <summary>{t.existingClasses}</summary>
          {#each program.classOccurrenceIds as id (id)}
            {@const row = classes.find(item => item.id === id)}
            {#if row}
              <label class="draft-check"><input type="checkbox" checked={included('class:' + id)} disabled={busy}
                onchange={(event) => onInclude('class:' + id, event.currentTarget.checked)} />
                {row.planned.title} · {nice(row.planned.placement.date)}</label>
            {/if}
          {/each}
        </details>
      {/if}
      {#if program.restDates?.length || program.weeklyTargets?.length}
        <details>
          <summary>{t.weeklyTargets} · {t.restDates}</summary>
          {#each program.weeklyTargets ?? [] as row, index}
            <label class="draft-check"><input type="checkbox" checked={included('target:' + index)} disabled={busy}
              onchange={(event) => onInclude('target:' + index, event.currentTarget.checked)} />
              {nice(row.weekStart)} · {row.count} × {row.activity} · {labels[row.priority]} · {row.included.length} {t.planned}</label>
          {/each}
          {#each program.restDates ?? [] as day (day)}
            <label class="draft-check"><input type="checkbox" checked={included('rest:' + day)} disabled={busy}
              onchange={(event) => onInclude('rest:' + day, event.currentTarget.checked)} />{t.restDates} · {nice(day)}</label>
          {/each}
        </details>
      {/if}
    {/if}
  </section>
  <section class="draft-card">
    <h2>{t.schedule}</h2>
    {#each program?.weeks ?? [] as week (week.start)}
      {@const workouts = program?.workouts.filter(row => (row.planned.placement.kind === 'week'
        ? row.planned.placement.date <= week.end && Date.parse(week.start) - Date.parse(row.planned.placement.date) <= 6 * 86400000
        : row.planned.placement.date >= week.start && row.planned.placement.date <= week.end)) ?? []}
      <details open={workouts.length > 0 && (program?.weeks?.length ?? 0) <= 4}>
        <summary>{nice(week.start)} – {nice(week.end)} · {week.focus} · {workouts.filter(row => included(row.id)).length}</summary>
        <ul>{#each week.priorities as priority}<li>{priority}</li>{/each}</ul>
        {#each workouts as workout (workout.id)}
          <AiDraftWorkout id={workout.id} {workout} included={included(workout.id)} {busy} {lang} locations={snapshot.locations}
            saved={snapshot.templates.some(row => row.id === workout.id)} {onInclude} {onEdit} {onSaveWorkout} />
        {/each}
      </details>
    {/each}
    {#each review.full.operations as row (row.id)}
      {#if row.op === 'selectClass'}
        <label class="draft-check"><input type="checkbox" checked={included(row.id)} disabled={busy}
          onchange={(event) => onInclude(row.id, event.currentTarget.checked)} />
          {t.classOp} · {row.planned.title} · {nice(row.planned.placement.date)} · {labels[row.priority]}</label>
      {:else}
        <AiDraftWorkout id={row.id} workout={'workout' in row ? row.workout : undefined} before={'before' in row ? row.before : undefined}
          summary={operation(row)} included={included(row.id)} fixed={review.full.scope.intent === 'replace'} {busy} {lang}
          locations={snapshot.locations} saved={snapshot.templates.some(item => item.id === row.id)} {onInclude} {onEdit} {onSaveWorkout} />
      {/if}
    {/each}
  </section>
{/if}
{#if review.suggestions.length}
  <section class="draft-card">
    <h2>{t.profile}</h2>
    {#each review.suggestions as row (row.id)}
      <article class="draft-row">
        <h3>{suggestionTitle(row.value)}</h3>
        {#if applied(row.id)}
          <p>{t.suggestionSaved} · {draft.proposal.profileDecisions[row.id].value}</p>
        {:else if declined(row.id)}
          <p>{t.declined} · {row.value.value}</p>
          <div class="draft-actions"><button type="button" disabled={busy} onclick={() => onSuggestion(row.id, 'undo')}>{t.undo}</button></div>
        {:else}
          <p>{t.before} · {(row.value.field === 'equipment.add' ? snapshot.profile?.questionnaire?.equipment
            : row.value.field === 'preferredRestDay' ? snapshot.profile?.questionnaire?.restPreferences
              : snapshot.profile?.temporaryTraining?.map(item => item.start + ' – ' + item.end + ' · ' + item.value).join(', ')) || t.none}</p>
          <form class="draft-form" onsubmit={(event) => suggestion(event, row.id, row.value)}>
            <label>{t.value}<input name="value" value={row.value.value} required maxlength={row.value.scope === 'profile' ? 120 : 500} /></label>
            {#if row.value.scope === 'temporary'}
              <div class="draft-fields">
                <label>{t.start}<input name="start" type="date" value={row.value.start} required /></label>
                <label>{t.end}<input name="end" type="date" value={row.value.end} required /></label>
              </div>
            {/if}
            <div class="draft-actions">
              <button disabled={busy}>{t.saveSuggestion}</button>
              <button type="button" disabled={busy} onclick={() => onSuggestion(row.id, 'decline')}>{t.decline}</button>
            </div>
          </form>
        {/if}
      </article>
    {/each}
  </section>
{/if}
