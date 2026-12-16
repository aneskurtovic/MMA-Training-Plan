<script lang="ts">
  import { formText, getPlacement } from '../calendar/schedule';
  import type { Locale } from '../shell';
  import StepEditor from '../training/StepEditor.svelte';
  import { copy as trainingCopy } from '../training/copy';
  import type { Category, Planner, Priority, Snapshot, Step } from '../training/planner';
  import { optionalNumber, readStepFields } from '../training/workout';
  import { planCopy } from './copy';
  import type { DateRange, DraftWorkout } from './types';

  let { model, lang, snapshot, bounds, defaultDate, workout, save, close }: {
    model: Planner; lang: Locale; snapshot: Snapshot; bounds: DateRange; defaultDate: string; workout?: DraftWorkout;
    save: (rows: DraftWorkout[]) => Promise<boolean>; close: () => void;
  } = $props();
  const t = $derived(planCopy[lang]);
  const categories = $derived(trainingCopy[lang].category);
  let templateId = $state('');
  const prescription = $derived(snapshot.templates.find(row => row.id === templateId)?.prescription ?? workout?.planned);
  let timing = $state('day');
  let steps = $state<Step[]>([]);
  let error = $state(false);

  $effect(() => {
    timing = workout?.planned.placement.kind ?? 'day';
    steps = [...(prescription?.steps ?? [])];
  });

  async function submit(event: SubmitEvent) {
    event.preventDefault();
    const form = new FormData(event.currentTarget as HTMLFormElement);
    try {
      const placement = getPlacement(model, form);
      const category = formText(form, 'category') as Category;
      const title = formText(form, 'title');
      const structured = readStepFields(model, form, steps);
      if (!title || !structured) throw new Error('invalid');
      const planned = { ...prescription, placement, category, title, timezone: snapshot.profile?.timezone ?? model.timezone,
        activity: category, duration: optionalNumber(form.get('duration')), notes: formText(form, 'notes'), steps: structured };
      const repeat = formText(form, 'repeat');
      const dates = repeat ? model.range(placement.date, repeat, 7) : [placement.date];
      if (!dates.length || (repeat && (repeat > bounds.end || repeat < placement.date))) throw new Error('invalid');
      const rows = dates.map(date => ({
        id: workout?.id ?? model.uid(), priority: formText(form, 'priority') as Priority,
        planned: { ...planned, placement: { ...placement, date } },
      }));
      if (rows.some(row => row.planned.placement.date > bounds.end || (placement.kind === 'week'
        ? model.shift(row.planned.placement.date, 6) : row.planned.placement.date) < bounds.start)) throw new Error('invalid');
      if (await save(rows)) close();
    } catch {
      error = true;
    }
  }
</script>

<div class="studio-card plan-stack">
  <h3>{workout ? t.editWorkout : t.addWorkout}</h3>
  {#if !workout && snapshot.templates.length}
    <label>{t.template}
      <select bind:value={templateId}>
        <option value="">—</option>
        {#each snapshot.templates as entry (entry.id)}<option value={entry.id}>{entry.prescription.title}</option>{/each}
      </select>
    </label>
  {/if}
  <form class="plan-stack" onsubmit={submit}>
    {#key templateId}
      <label>{t.title}<input name="title" value={prescription?.title ?? ''} required maxlength="120" /></label>
      <div class="plan-fields">
        <label>{t.category}<select name="category" value={prescription?.category ?? 'strength'}>
          {#each model.categories as category}<option value={category}>{categories[category as Category]}</option>{/each}
        </select></label>
        <label>{t.priority}<select name="priority" value={workout?.priority ?? 'essential'}>
          {#each model.priorities as priority}<option value={priority}>{t[priority as Priority]}</option>{/each}
        </select></label>
        <label>{t.date}<input type="date" name="date" value={workout?.planned.placement.date ?? defaultDate} required /></label>
        <label>{t.timing}<select bind:value={timing} name="timing">
          {#each ['day', 'exact', 'window', 'week'] as kind}<option value={kind}>{t[kind as 'day' | 'exact' | 'window' | 'week']}</option>{/each}
        </select></label>
        {#if timing === 'exact'}
          <label>{t.from}<input name="time" type="time" required value={prescription?.placement.kind === 'exact' ? prescription.placement.time : ''} /></label>
        {:else if timing === 'window'}
          <label>{t.from}<input name="start" type="time" required value={prescription?.placement.kind === 'window' ? prescription.placement.start : ''} /></label>
          <label>{t.until}<input name="end" type="time" required value={prescription?.placement.kind === 'window' ? prescription.placement.end : ''} /></label>
        {/if}
        <label>{t.duration}<input name="duration" type="number" min="1" max="1440" value={prescription?.duration ?? ''} /></label>
        {#if !workout}<label>{t.repeatWeekly}<input name="repeat" type="date" max={bounds.end} /></label>{/if}
      </div>
      <label>{t.notes}<textarea name="notes" rows="2" maxlength="4000" value={prescription?.notes ?? ''}></textarea></label>
      <StepEditor {lang} bind:steps unit={snapshot.profile?.units === 'imperial' ? 'lb' : 'kg'} />
    {/key}
    {#if error}<p role="alert">{t.errors.workoutDates}</p>{/if}
    <div class="plan-actions"><button class="studio-primary">{t.saveWorkout}</button><button type="button" onclick={close}>{t.close}</button></div>
  </form>
</div>
