
<script lang="ts">
  import type {Locale} from '../shell';
  import type {Planner} from '../training/planner';
  import AiDraftWorkspace from './AiDraftWorkspace.svelte';
  import AiPlanning from './AiPlanning.svelte';
  import {workspaceCopy} from './workspace-copy';
  import type {Intent} from './workspace-types';

  type Connection = ReturnType<typeof import('../../../planner/account-sync.js').accountSync>;
  let {model, lang, connection, hash}: {model: Planner; lang: Locale; connection: Connection; hash: string} = $props();
  const t = $derived(workspaceCopy[lang]);
  const initial = $derived.by(() => {
    const route = /^#ai:(week|remaining|replace|continue)(?::([a-zA-Z0-9][a-zA-Z0-9:_-]{0,127}))?$/.exec(hash);
    return route ? {intent: route[1] as Intent, id: route[2]} : undefined;
  });
</script>

<div class="destination">
  {#if hash !== '#ai:two-week'}
    <header><h1>{t.title}</h1><p>{t.intro}</p></header>
  {/if}
  <nav aria-label={t.title}>
    <a class="button" aria-current={hash === '#ai:two-week' ? undefined : 'page'} href="#ai">{t.workspace}</a>
    <a class="button" aria-current={hash === '#ai:two-week' ? 'page' : undefined} href="#ai:two-week">{t.twoWeek}</a>
  </nav>
  {#if hash === '#ai:two-week'}
    <AiPlanning {model} {lang} {connection} />
  {:else}
    {#key hash}
      <AiDraftWorkspace {model} {lang} {connection} {initial} />
    {/key}
  {/if}
</div>

<style>
  .destination { display: grid; gap: 1rem; min-width: 0; }
  header { display: grid; gap: .35rem; }
  p { margin: 0; color: var(--muted); }
  nav { display: flex; gap: .5rem; flex-wrap: wrap; }
  nav a { min-height: 44px; align-content: center; }
  nav [aria-current] { border-color: var(--accent); color: var(--accent); }
</style>
