
<script lang="ts">
  import type {Locale} from '../shell';
  import type {DraftWorkout} from '../plans/types';
  import type {Prescription} from '../training/planner';
  import {activationCopy} from './activation-copy';
  import {workspaceCopy} from './workspace-copy';
  import type {BookingEdit} from './workspace-types';
  let {id, workout, before, summary, included, lang, locations, saved, busy, fixed = false,
    onInclude, onEdit, onSaveWorkout}: {
    id: string; workout?: DraftWorkout; before?: Prescription; summary?: string; included: boolean;
    lang: Locale; locations: {id: string; name: string}[]; saved: boolean; busy: boolean; fixed?: boolean;
    onInclude: (id: string, include: boolean) => void; onEdit: (id: string, edit: BookingEdit) => void;
    onSaveWorkout: (workout: DraftWorkout) => void;
  } = $props();
  let editing = $state(false);
  const t = $derived(workspaceCopy[lang]);
  const labels = $derived(activationCopy[lang]);
  const planned = $derived(workout?.planned);

  function describe(row: Prescription) {
    const placement = row.placement;
    return [placement.date,
      placement.kind === 'exact' ? placement.time : placement.kind === 'window' ? placement.start + '–' + placement.end
        : placement.kind === 'week' ? t.flexible : labels.anyTime,
      row.duration === null ? '' : row.duration + ' ' + labels.minutes,
      locations.find(place => place.id === row.locationId)?.name,
    ].filter(Boolean).join(' · ');
  }
  function edit(event: SubmitEvent) {
    event.preventDefault();
    if (!planned) return;
    const fields = new FormData(event.currentTarget as HTMLFormElement);
    onEdit(id, {title: String(fields.get('title')), date: String(fields.get('date')),
      ...(fields.has('time') ? {time: String(fields.get('time'))} : {}),
      minutes: Number(fields.get('minutes')), locationId: String(fields.get('location')) || null});
    editing = false;
  }
</script>

{#snippet details(row: Prescription)}
  {#if row.notes}<p>{row.notes}</p>{/if}
  {#if row.steps?.length}
    <ol>
      {#each row.steps as step (step.id)}
        <li>{step.title}
          {#if step.target}
            <span> · {step.target.count}{step.target.reps === undefined ? '' : ' × ' + step.target.reps}
              {step.target.load === undefined ? '' : ' · ' + step.target.load + ' ' + step.target.unit}</span>
          {/if}
          {#if step.instructions}<p>{step.instructions}</p>{/if}
        </li>
      {/each}
    </ol>
  {/if}
{/snippet}

<article class="draft-row">
  <label class="draft-check">
    <input type="checkbox" checked={included} disabled={busy} onchange={(event) => onInclude(id, event.currentTarget.checked)} />
    <span>{t.include} · <strong>{planned?.title ?? before?.title ?? ''}</strong></span>
  </label>
  {#if summary}<p>{summary}</p>{/if}
  {#if planned}<p>{describe(planned)}{workout?.priority ? ' · ' + labels[workout.priority] : ''}</p>{/if}
  {#if before || planned?.steps?.length || planned?.notes}
    <details open={!!before}>
      <summary>{t.workout}</summary>
      <div class="draft-fields">
        {#if before}<div><strong>{t.before} · {before.title}</strong><p>{describe(before)}</p>{@render details(before)}</div>{/if}
        {#if planned}<div>{#if before}<strong>{t.after} · {planned.title}</strong>{/if}{@render details(planned)}</div>{/if}
      </div>
    </details>
  {/if}
  {#if planned && workout}
    {#if editing}
      <form class="draft-form" onsubmit={edit}>
        <label>{t.titleField}<input name="title" value={planned.title} required maxlength="120" /></label>
        <div class="draft-fields">
          <label>{t.date}<input name="date" type="date" value={planned.placement.date} required readonly={fixed} /></label>
          {#if planned.placement.kind === 'exact' || planned.placement.kind === 'day'}
            <label>{t.time}<input name="time" type="time" value={planned.placement.kind === 'exact' ? planned.placement.time : ''} /></label>
          {/if}
          <label>{t.minutes}<input name="minutes" type="number" min="1" max="1440" value={planned.duration ?? ''} required /></label>
          <label>{t.location}
            <select name="location" value={planned.locationId ?? ''}>
              <option value="">{t.noLocation}</option>
              {#each locations as location (location.id)}<option value={location.id}>{location.name}</option>{/each}
            </select>
          </label>
        </div>
        <div class="draft-actions"><button disabled={busy}>{t.save}</button>
          <button type="button" onclick={() => editing = false}>{t.cancel}</button></div>
      </form>
    {:else}
      <div class="draft-actions">
        <button type="button" disabled={busy} onclick={() => editing = true}>{t.edit}</button>
        <button type="button" disabled={busy || saved} onclick={() => onSaveWorkout(workout!)}>{saved ? t.workoutSaved : t.saveWorkout}</button>
      </div>
    {/if}
  {/if}
</article>
