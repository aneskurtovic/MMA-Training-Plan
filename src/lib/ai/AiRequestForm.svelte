
<script lang="ts">
  import {untrack} from 'svelte';
  import type {Locale} from '../shell';
  import {localDate, type Planner} from '../training/planner';
  import {contextLabel, profileFields} from './prompt';
  import {availableTargets, maxDays, prepareRequest, type WorkspaceSnapshot} from './workspace-request';
  import {workspaceCopy} from './workspace-copy';
  import {campHold} from '../plans/types';
  import {intents, type Competition, type Intent, type WorkspaceRequest} from './workspace-types';

  let {model, snapshot, lang, initial, busy, onPrepare}: {
    model: Planner; snapshot: WorkspaceSnapshot; lang: Locale;
    initial?: {intent: Intent; id?: string}; busy: boolean; onPrepare: (request: WorkspaceRequest) => void;
  } = $props();
  const t = $derived(workspaceCopy[lang]);
  const today = $derived(localDate(snapshot.profile?.timezone ?? 'UTC'));
  const launch = untrack(() => initial);
  let intent = $state<Intent>(launch?.intent ?? 'create');
  let start = $state('');
  let end = $state('');
  let weeks = $state(4);
  let open = $state(true);
  let planId = $state(launch?.intent === 'remaining' || launch?.intent === 'continue' ? launch.id ?? '' : '');
  let targetId = $state(launch?.intent === 'replace' ? launch.id ?? '' : '');
  let discipline = $state('');
  let eventDate = $state('');
  let status = $state<Competition['dateStatus']>('estimated');
  let brief = $state('');
  let language = $state<Locale | ''>('');
  let classes = $state(true);
  let places = $state(true);
  let busyTimes = $state(true);
  let history = $state(false);
  let temporary = $state(false);
  let excluded = $state<Record<string, boolean>>({});
  let error = $state(false);
  const source = $derived(snapshot.plans.find(row => row.id === planId));
  const postponed = $derived(intent === 'remaining' && source?.competition && campHold(source) ? source.competition : undefined);
  const targets = $derived(availableTargets(model, snapshot, today).filter(row => row.planned.placement.kind !== 'week'));
  const fields = $derived(snapshot.profile ? profileFields(snapshot.profile, lang) : []);
  const showDates = $derived(intent !== 'week' && intent !== 'replace');
  const startDate = $derived(start || (intent === 'remaining' && source && source.start > today ? source.start : today));
  const constraints = $derived(snapshot.profile?.temporaryTraining?.filter(row => row.end >= today) ?? []);

  function submit(event: SubmitEvent) {
    event.preventDefault();
    error = false;
    try {
      const openDuration = ['create', 'convert', 'continue'].includes(intent) && open;
      const competition = intent === 'competition' || postponed
        ? {discipline: postponed?.discipline ?? discipline.trim(), date: eventDate, dateStatus: status} : undefined;
      const last = competition ? eventDate : intent === 'remaining' ? end || source?.end || today
        : model.shift(startDate, (openDuration ? maxDays : weeks * 7) - 1);
      const request = prepareRequest(model, snapshot, {id: model.uid(), intent, start: startDate, end: last,
        openDuration, planId, targetId, brief, language: language || lang, competition, history,
        choices: {excluded, classes, places, busy: busyTimes}});
      if (temporary) request.context.temporaryTraining = constraints
        .filter(row => model.inRange(row.start, request.start, request.end) || model.inRange(request.start, row.start, row.end))
        .map(row => row.start + ' – ' + row.end + ' · ' + row.value).join('\n').slice(0, 1000);
      onPrepare(request);
    } catch {
      error = true;
    }
  }
</script>

<form class="draft-form" onsubmit={submit}>
  <label>{t.task}
    <select bind:value={intent} onchange={() => {start = ''; end = ''; planId = ''; error = false;}}>
      {#each intents as item}<option value={item}>{t[item]}</option>{/each}
    </select>
  </label>
  {#if intent === 'remaining' || intent === 'continue'}
    <label>{intent === 'continue' ? t.previous : t.active}
      <select bind:value={planId} required>
        <option value="">{t.choose}</option>
        {#each snapshot.plans.filter(row => intent === 'continue' ? row.status === 'archived' : row.status === 'active'
          || (row.status === 'upcoming' && row.competition && campHold(row))) as item (item.id)}
          <option value={item.id}>{item.title} · {item.start} – {item.end}</option>
        {/each}
      </select>
    </label>
  {:else if intent === 'replace'}
    <label>{t.target}
      <select bind:value={targetId} required>
        <option value="">{t.choose}</option>
        {#each targets as item (item.id)}
          <option value={item.id}>{item.planned.placement.date} · {item.planned.title}</option>
        {/each}
      </select>
    </label>
  {:else if intent === 'week'}
    <p>{t.currentWeek} · {model.shift(model.monday(today), 7)} – {model.shift(model.monday(today), 13)}</p>
  {/if}
  {#if showDates}
    <div class="draft-fields">
      <label>{t.start}<input type="date" min={today} value={startDate} required onchange={(event) => start = event.currentTarget.value} /></label>
      {#if intent === 'remaining' && !postponed}
        <label>{t.end}<input type="date" min={startDate} value={end || source?.end || today} required onchange={(event) => end = event.currentTarget.value} /></label>
      {:else if intent === 'competition' || postponed}
        <label>{t.eventDate}<input type="date" min={startDate} bind:value={eventDate} required /></label>
        {#if !postponed}<label>{t.discipline}<input type="text" bind:value={discipline} required maxlength="120" /></label>{/if}
        <label>{t.eventStatus}
          <select bind:value={status}><option value="estimated">{t.estimated}</option><option value="confirmed">{t.confirmed}</option></select>
        </label>
      {:else if !open}
        <label>{t.length}<input type="number" min="1" max="52" bind:value={weeks} required /></label>
      {/if}
    </div>
    {#if intent !== 'remaining' && intent !== 'competition'}
      <label class="draft-check"><input type="checkbox" bind:checked={open} />{t.open}</label>
    {/if}
  {/if}
  <label>{t.brief}<textarea rows="2" maxlength="1000" bind:value={brief}></textarea></label>
  <details>
    <summary>{t.context}</summary>
    <label>{t.language}
      <select value={language || lang} onchange={(event) => language = event.currentTarget.value as Locale}>
        <option value="en">{t.languageEn}</option><option value="bs">{t.languageBs}</option>
      </select>
    </label>
    {#each fields as field (field.key)}
      <label class="draft-check"><input type="checkbox" checked={!(excluded[field.key] ?? !field.suggested)}
        onchange={(event) => excluded[field.key] = !event.currentTarget.checked} />{contextLabel(field.key, lang)} · {field.value}</label>
    {/each}
    <label class="draft-check"><input type="checkbox" bind:checked={classes} />{t.classes}</label>
    <label class="draft-check"><input type="checkbox" bind:checked={places} />{t.places}</label>
    <label class="draft-check"><input type="checkbox" bind:checked={busyTimes} />{t.busy}</label>
    {#if intent === 'continue' || intent === 'remaining'}
      <label class="draft-check"><input type="checkbox" bind:checked={history} />{t.history}</label>
    {/if}
    {#if constraints.length}<label class="draft-check"><input type="checkbox" bind:checked={temporary} />{t.temporary}</label>{/if}
  </details>
  <div class="draft-actions"><button class="studio-primary" disabled={busy}>{t.startRequest}</button></div>
  {#if error}<p role="alert">{t.invalidScope}</p>{/if}
</form>
