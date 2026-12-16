<script lang="ts">
  import {onMount, tick} from 'svelte';
  import type {Locale} from '../shell';
  import {localDate, type Planner} from '../training/planner';
  import type {PlanRequest} from './contract';
  import {assemblePrompt, contextLabel, createRequest, profileFields, type PromptChoices, type PromptSnapshot} from './prompt';
  import {promptCopy} from './prompt-copy';

  let {model, lang, request, onSaved}: {
    model: Planner;
    lang: Locale;
    request: PlanRequest | null;
    onSaved: (value: PlanRequest) => void;
  } = $props();

  type Message = 'copied' | 'manual' | 'changed' | 'failed';
  function defaultChoices(): PromptChoices {
    return {excluded: {}, classes: true, places: true, busy: true};
  }

  let snapshot = $state.raw<PromptSnapshot>();
  let loadFailed = $state(false);
  let startInput = $state('');
  let languageOverride = $state<Locale>();
  let choices = $state(defaultChoices());
  let ref = $state('');
  let preview = $state<HTMLTextAreaElement>();
  let copying = $state(false);
  let message = $state<Message>();
  let previousRequest: string | undefined;

  const t = $derived(promptCopy[lang]);
  const profile = $derived(snapshot?.profile);
  const minimum = $derived(profile ? localDate(profile.timezone) : '');
  const start = $derived(startInput || minimum);
  const language = $derived(languageOverride ?? lang);
  const fields = $derived(profile ? profileFields(profile, lang) : []);
  const validStart = $derived(model.isDate(start) && start >= minimum && start <= '9999-12-18');
  const candidate = $derived(request ?? (validStart && profile && snapshot && ref
    ? createRequest(model, snapshot, profile, ref, start, language, choices) : null));
  const text = $derived(candidate ? assemblePrompt(candidate) : '');

  function acceptSnapshot(value: PromptSnapshot) {
    if (!snapshot || value.revision >= snapshot.revision) snapshot = value;
  }

  async function refresh() {
    try {
      acceptSnapshot(await model.load() as unknown as PromptSnapshot);
      loadFailed = false;
    } catch {
      loadFailed = true;
    }
  }

  onMount(() => {
    ref = model.uid();
    void refresh();
    const events = ['sylar:local-change', 'sylar:cloud-change'];
    for (const event of events) window.addEventListener(event, refresh);
    return () => {
      for (const event of events) window.removeEventListener(event, refresh);
    };
  });

  $effect(() => {
    const next = request?.id;
    if (previousRequest && previousRequest !== next) {
      message = undefined;
      if (!next) {
        ref = model.uid();
        choices = defaultChoices();
        startInput = '';
        languageOverride = undefined;
      }
    }
    previousRequest = next;
  });

  async function persist(value: PlanRequest, selected: PromptChoices) {
    for (let attempt = 0; attempt < 3; attempt++) {
      const current = await model.load() as unknown as PromptSnapshot;
      acceptSnapshot(current);
      if (!current.profile || value.start < localDate(current.profile.timezone)
        || JSON.stringify(createRequest(model, current, current.profile, value.id, value.start, value.language, selected)) !== JSON.stringify(value)) {
        throw new Error('changed');
      }
      if (current.requests.some(item => item.id === value.id)) return;
      try {
        acceptSnapshot(await model.commit({...current, requests: [...current.requests, value]}, current.revision) as unknown as PromptSnapshot);
        window.dispatchEvent(new Event('sylar:local-change'));
        return;
      } catch (error) {
        if (!(error instanceof Error) || error.message !== 'stale') throw error;
      }
    }
    throw new Error('changed');
  }

  async function copyPrompt() {
    const value = candidate;
    if (!value || copying) return;
    const exactText = text;
    const isSaved = !!request;
    copying = true;
    message = undefined;
    try {
      if (!isSaved) {
        await persist(value, $state.snapshot(choices));
        onSaved(value);
      }
      try {
        await navigator.clipboard.writeText(exactText);
        message = 'copied';
      } catch {
        message = 'manual';
        await tick();
        preview?.focus();
        preview?.select();
      }
    } catch (error) {
      message = error instanceof Error && error.message === 'changed' ? 'changed' : 'failed';
    } finally {
      copying = false;
    }
  }
</script>

<div class="studio-card prompt-builder" aria-labelledby="prompt-builder-title">
  <h2 id="prompt-builder-title">{t.title}</h2>
  {#if !request}
    {#if loadFailed}
      <p role="alert">{t.loadFailed}</p>
      <button type="button" onclick={refresh}>{t.retry}</button>
    {:else if !profile}
      <p role="status">{t.loading}</p>
    {:else}
      <div class="prompt-controls">
        <label>
          {t.start}
          <input type="date" min={minimum} max="9999-12-18" value={start} disabled={copying}
            oninput={(event) => { startInput = event.currentTarget.value; message = undefined; }} />
        </label>
        <label>
          {t.language}
          <select value={language} disabled={copying}
            onchange={(event) => { languageOverride = event.currentTarget.value as Locale; message = undefined; }}>
            <option value="en">{t.english}</option>
            <option value="bs">{t.bosnian}</option>
          </select>
        </label>
      </div>
      <details>
        <summary>{t.chooseContext}</summary>
        <fieldset class="prompt-context" disabled={copying}>
          {#each fields as field (field.key)}
            <label>
              <input type="checkbox" checked={!(choices.excluded[field.key] ?? !field.suggested)}
                onchange={(event) => { choices.excluded[field.key] = !event.currentTarget.checked; message = undefined; }} />
              <span>{contextLabel(field.key, lang)} <small>{field.value}</small></span>
            </label>
          {/each}
          <label><input type="checkbox" bind:checked={choices.classes} /> {t.classes}</label>
          <label><input type="checkbox" bind:checked={choices.places} /> {t.places}</label>
          <label><input type="checkbox" bind:checked={choices.busy} /> {t.busy}</label>
        </fieldset>
      </details>
      {#if !validStart}<p class="prompt-message" role="alert">{t.invalidStart}</p>{/if}
    {/if}
  {/if}
  {#if candidate}
    <p class="prompt-range">{t.range(candidate.start, candidate.end, candidate.timezone)}</p>
    <p class="prompt-help">{t.privacy}</p>
    <label>
      {t.preview}
      <textarea readonly spellcheck="false" rows="8" value={text} bind:this={preview}></textarea>
    </label>
    <button class="studio-primary copy-prompt" type="button" disabled={copying} onclick={copyPrompt}>
      {copying ? t.copying : t.copy}
    </button>
  {/if}
  {#if message}
    <p class="prompt-message" role={message === 'failed' || message === 'changed' ? 'alert' : 'status'}>{t[message]}</p>
  {/if}
</div>

<style>
  .prompt-builder {
    display: grid;
    gap: .85rem;
    min-width: 0;
  }

  h2 { margin: 0; }
  .prompt-builder :is(p, label, fieldset) { margin: 0; }
  .prompt-controls { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: .75rem; }
  label:not(.prompt-context label) { display: grid; gap: .35rem; color: var(--text); font-weight: 600; }
  select, input[type="date"], textarea { width: 100%; }
  select, input[type="date"], summary { min-height: 44px; }
  summary { cursor: pointer; padding-block: .65rem; }
  .prompt-context {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(min(100%, 15rem), 1fr));
    gap: .35rem .75rem;
    border: 0;
    padding: 0;
  }
  .prompt-context label {
    align-items: flex-start;
    display: flex;
    gap: .5rem;
    min-height: 44px;
    color: var(--text);
    padding-block: .25rem;
    overflow-wrap: anywhere;
  }
  .prompt-context input { flex-shrink: 0; margin-top: .2rem; width: 1rem; height: 1rem; }
  .prompt-context small { display: block; color: var(--muted); }
  .prompt-range { color: var(--text); font-variant-numeric: tabular-nums; }
  .prompt-help, .prompt-message { color: var(--muted); font-size: .875rem; }
  textarea {
    min-height: 10rem;
    max-height: 60vh;
    resize: vertical;
    font: .875rem/1.5 ui-monospace, monospace;
    color: var(--text);
  }
  .copy-prompt { justify-self: start; }

  @media (max-width: 450px) {
    .prompt-controls { grid-template-columns: minmax(0, 1fr); }
  }
</style>
