<script lang="ts">
  import {tick} from 'svelte';
  import type {Locale} from '../shell';
  import {profileCopy} from './copy';
  import {dateInZone, formatDate, inputText, inWeightUnit, measurementUnit, type Profile, type Weight} from './model';

  let {lang, profile, saving, onSave}: {
    lang: Locale;
    profile: Profile;
    saving: boolean;
    onSave: (entry: Omit<Weight, 'id'>, id?: string) => Promise<boolean>;
  } = $props();

  const messages = $derived(profileCopy[lang]);
  const locale = $derived(lang === 'bs' ? 'bs-BA' : 'en');
  const preferredUnit = $derived(measurementUnit(profile.units));
  const date = $derived(dateInZone(profile.timezone));
  const sorted = $derived([...profile.weights].reverse().sort((left, right) => right.date.localeCompare(left.date)));
  const latest = $derived(sorted[0]);
  let editId = $state<string | undefined>();
  const editing = $derived(sorted.find(weight => weight.id === editId));
  let weightDateInput = $state<HTMLInputElement>();
  let range = $state('30');
  const priorDate = (day: string, days: number) => {
    const start = new Date(day + 'T00:00:00Z');
    start.setUTCDate(start.getUTCDate() - days);
    return start.toISOString().slice(0, 10);
  };
  const trend = $derived(sorted.filter(weight => range === 'all' || weight.date >= priorDate(date, Number(range) - 1)));
  const change = $derived(trend.length < 2 ? null
    : inWeightUnit(trend[0], preferredUnit) - inWeightUnit(trend[trend.length - 1], preferredUnit));

  function valueText(value: number, signed = false) {
    return new Intl.NumberFormat(locale, {maximumFractionDigits: 2, signDisplay: signed ? 'exceptZero' : 'auto'}).format(value);
  }

  async function edit(id: string) {
    editId = id;
    await tick();
    weightDateInput?.focus();
  }

  async function save(event: SubmitEvent) {
    event.preventDefault();
    const form = event.currentTarget as HTMLFormElement;
    const fields = new FormData(form);
    const value = Number(inputText(fields, 'value'));
    if (!Number.isFinite(value) || value <= 0) return;
    if (await onSave({
      date: inputText(fields, 'date'), value, unit: fields.get('unit') === 'lb' ? 'lb' : 'kg',
    }, editId)) {
      form.reset();
      editId = undefined;
    }
  }
</script>

<section class="athlete-feature">
  <h1>{messages.weight}</h1>
  {#if latest}
    <div class="athlete-card">
      <p>{messages.latest}</p>
      <strong class="athlete-number">{valueText(latest.value)} {latest.unit}</strong>
      <time datetime={latest.date}>{formatDate(latest.date, locale)}</time>
      {#if profile.questionnaire?.targetWeight}
        <p>{messages.target} · {valueText(profile.questionnaire.targetWeight.value)} {profile.questionnaire.targetWeight.unit}</p>
      {/if}
    </div>
  {/if}

  <section class="athlete-card">
    <h2>{editing ? messages.editWeight : messages.logWeight}</h2>
    {#if !editing}<p>{messages.weightHint}</p>{/if}
    {#key editId}
      <form class="athlete-fields" onsubmit={save}>
        <label>{messages.weightDate}
          <input type="date" name="date" max={editing && editing.date > date ? editing.date : date} value={editing?.date ?? date} bind:this={weightDateInput} required />
        </label>
        <div class="athlete-pair">
          <label>{messages.weightValue}
            <input type="number" name="value" min="0.01" step="any" value={editing?.value ?? ''} required />
          </label>
          <label>{messages.unit}
            <select name="unit" value={editing?.unit ?? preferredUnit}>
              <option value="kg">kg</option><option value="lb">lb</option>
            </select>
          </label>
        </div>
        <div class="athlete-actions">
          <button class="studio-primary" type="submit" disabled={saving}>{editing ? messages.save : messages.logWeight}</button>
          {#if editing}<button type="button" onclick={() => { editId = undefined; }}>{messages.cancel}</button>{/if}
        </div>
      </form>
    {/key}
  </section>

  {#if latest}
    <section class="athlete-card">
      <h2>{messages.trend}</h2>
      <label>{messages.range}
        <select bind:value={range}>
          <option value="30">{messages.days30}</option>
          <option value="90">{messages.days90}</option>
          <option value="all">{messages.all}</option>
        </select>
      </label>
      {#if change !== null}
        <p><strong>{valueText(change, true)} {preferredUnit}</strong>
          · {formatDate(trend[trend.length - 1].date, locale)} – {formatDate(trend[0].date, locale)}
        </p>
      {:else}
        <p>{messages.fewerWeights}</p>
      {/if}
    </section>
  {/if}

  <section class="athlete-card">
    <h2>{messages.history}</h2>
    {#if latest}
      <ul class="athlete-list athlete-weights">
        {#each sorted as entry (entry.id)}
          <li>
            <time datetime={entry.date}>{formatDate(entry.date, locale)}</time>
            <strong>{valueText(entry.value)} {entry.unit}</strong>
            <button type="button" onclick={() => { void edit(entry.id); }}>{messages.edit}</button>
          </li>
        {/each}
      </ul>
    {:else}
      <p>{messages.noWeights}</p>
    {/if}
  </section>
</section>
