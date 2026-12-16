<script lang="ts">
  import type { Locale } from '../shell';
  import { copy } from './copy';
  import type { LoadUnit, Step } from './planner';

  let { lang, steps = $bindable(), unit }: { lang: Locale; steps: Step[]; unit: LoadUnit } = $props();
  const t = $derived(copy[lang]);

  function add() {
    if (steps.length < 100) steps = [...steps, { id: crypto.randomUUID(), title: '' }];
  }
</script>

<div class="step-editor">
  {#each steps as step, index (step.id)}
    <section aria-label={t.steps + ' ' + (index + 1)}>
      <label>{t.stepName}<input name={step.id + '-title'} value={step.title} required maxlength="120" /></label>
      <label>{t.instructions}<textarea name={step.id + '-instructions'} rows="2" maxlength="1000" value={step.instructions ?? ''}></textarea></label>
      <div class="targets">
        <label>{t.sets}<input name={step.id + '-count'} type="number" min="1" max="100" value={step.target?.count ?? ''} /></label>
        <label>{t.targetReps}<input name={step.id + '-reps'} type="number" min="0" max="10000" value={step.target?.reps ?? ''} /></label>
        <label>{t.targetLoad}<input name={step.id + '-load'} type="number" min="0" max="100000" step="any" value={step.target?.load ?? ''} /></label>
        <label>{t.unit}
          <select name={step.id + '-unit'}>
            <option selected={(step.target?.unit ?? unit) === 'kg'}>kg</option>
            <option selected={(step.target?.unit ?? unit) === 'lb'}>lb</option>
          </select>
        </label>
      </div>
      <button type="button" onclick={() => { steps = steps.filter(row => row.id !== step.id); }}>{t.removeStep}</button>
    </section>
  {/each}
  <button type="button" onclick={add} disabled={steps.length >= 100}>{t.addStep}</button>
</div>

<style>
  .step-editor, section, label { display: grid; gap: .4rem; }
  section { border: 1px solid var(--border); border-radius: 8px; padding: .7rem; }
  .targets { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: .4rem; }
  label, input, select, textarea { min-width: 0; width: 100%; }
  button { width: fit-content; }
</style>
