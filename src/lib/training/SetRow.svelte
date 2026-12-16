<script lang="ts">
  import type { Locale } from '../shell';
  import { copy } from './copy';
  import type { LoadUnit, MarkStatus, SetResult } from './planner';
  import { measured, parseSet } from './workout';

  let { lang, index, result, unit, busy, readonly, onmark, onresult }: {
    lang: Locale;
    index: number;
    result?: SetResult;
    unit: LoadUnit;
    busy: boolean;
    readonly: boolean;
    onmark: (status?: MarkStatus) => Promise<void>;
    onresult: (result: SetResult) => Promise<boolean>;
  } = $props();
  const t = $derived(copy[lang]);
  let editing = $state(false);
  let invalid = $state(false);

  async function save(event: SubmitEvent) {
    event.preventDefault();
    const next = parseSet(new FormData(event.currentTarget as HTMLFormElement), index);
    invalid = next === null;
    if (next && await onresult(next)) editing = false;
  }
</script>

<div class="set-row">
  <div class="set-info">
    <strong>{t.set(index + 1)}</strong>
    {#if result?.status}<small>{result.status === 'done' ? t.stepDone : t.skipped}</small>{/if}
    {#if result?.reps !== undefined}<small>{t.repsRecorded(result.reps)}</small>{/if}
    {#if result?.load !== undefined}<small>{result.load} {result.unit}</small>{/if}
  </div>
  {#if !readonly}
    <div class="set-actions">
      <button type="button" disabled={busy} aria-pressed={result?.status === 'done'}
        aria-label={t.set(index + 1) + ' · ' + (result?.status === 'done' ? t.clearSet : t.doneSet)}
        onclick={() => onmark(result?.status === 'done' ? undefined : 'done')}>{result?.status === 'done' ? t.clearStep : t.stepDone}</button>
      <button type="button" disabled={busy} aria-pressed={result?.status === 'skipped'}
        aria-label={t.set(index + 1) + ' · ' + (result?.status === 'skipped' ? t.clearSet : t.skipSet)}
        onclick={() => onmark(result?.status === 'skipped' ? undefined : 'skipped')}>{result?.status === 'skipped' ? t.clearStep : t.skipped}</button>
      <button type="button" aria-expanded={editing} disabled={busy} onclick={() => { editing = !editing; invalid = false; }}>
        {editing ? t.close : result && measured(result) ? t.editDetails : t.addSet}
      </button>
    </div>
  {/if}
  {#if editing && !readonly}
    <form onsubmit={save}>
      <fieldset disabled={busy}>
        <label>{t.reps}<input name="reps" type="number" inputmode="numeric" min="0" max="10000" value={result?.reps ?? ''} /></label>
        <label>{t.load}<input name="load" type="number" inputmode="decimal" min="0" max="100000" step="any" value={result?.load ?? ''} /></label>
        <label>{t.unit}<select name="unit"><option selected={(result?.unit ?? unit) === 'kg'}>kg</option><option selected={(result?.unit ?? unit) === 'lb'}>lb</option></select></label>
      </fieldset>
      {#if invalid}<p role="alert">{t.invalidResult}</p>{/if}
      <button type="submit" disabled={busy}>{t.saveSet}</button>
      {#if result && measured(result)}
        <button type="button" disabled={busy} onclick={async () => { if (await onresult({ index })) editing = false; }}>{t.clearResult}</button>
      {/if}
    </form>
  {/if}
</div>

<style>
  .set-row { display: grid; gap: .5rem; border-top: 1px solid var(--border); padding-block: .55rem; }
  .set-info, .set-actions { display: flex; flex-wrap: wrap; align-items: center; gap: .35rem .65rem; }
  small { color: var(--muted); }
  button, input, select { min-height: 44px; }
  button[aria-pressed="true"] { border-color: var(--accent); }
  fieldset { display: grid; gap: .4rem; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr) auto; padding: 0; margin: 0 0 .6rem; border: 0; }
  label { display: grid; gap: .2rem; }
  input { min-width: 0; width: 100%; }
  form p { color: var(--danger); }
</style>
