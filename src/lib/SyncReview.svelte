<script lang="ts">
  import type {Locale} from './shell';

  type Part = string | {key: string; id: string | number};
  export type SyncConflict = {id: string; changes: {path: Part[]; local?: unknown; remote?: unknown}[]};

  let {items, lang, busy, resolve}: {
    items: SyncConflict[]; lang: Locale; busy: boolean; resolve: (item: SyncConflict, local: boolean) => void;
  } = $props();
  let open = $state(false);
  const t = $derived(lang === 'bs' ? {
    review: 'Potrebna provjera', help: 'Izaberi vrijednost za svaku neusaglašenu izmjenu. Izbor možeš odgoditi.',
    device: 'S ovog uređaja', account: 'S računa', missing: 'Nema vrijednosti', later: 'Odluči kasnije',
    useDevice: 'Zadrži s ovog uređaja', useAccount: 'Zadrži s računa',
  } : {
    review: 'Needs review', help: 'Choose a value for each conflicting edit, or come back to it later.',
    device: 'This device', account: 'Account', missing: 'No value', later: 'Decide later',
    useDevice: 'Keep this device’s value', useAccount: 'Keep the account value',
  });
  const fields: Record<string, string> = $derived(lang === 'bs' ?
    {logs: 'Zapisi', progress: 'Napredak', occurrences: 'Treninzi', duration: 'Trajanje (min)', notes: 'Bilješke', effort: 'Napor', steps: 'Koraci', status: 'Status'} :
    {logs: 'Logs', progress: 'Progress', occurrences: 'Workouts', duration: 'Duration (min)', notes: 'Notes', effort: 'Effort', steps: 'Steps', status: 'Status'});

  function label(path: Part[]) {
    return path.map(part => typeof part === 'string' ? fields[part] ?? part : String(part.id)).join(' / ');
  }

  function display(value: unknown) {
    if (value === undefined || value === null) return t.missing;
    return typeof value === 'string' ? value : JSON.stringify(value, null, 2);
  }
</script>

{#if items.length}
  <section class="studio-card sync-review">
    <button type="button" aria-expanded={open} onclick={() => { open = !open; }}>{t.review} ({items.length})</button>
    {#if open}
      <p>{t.help}</p>
      {#each items as item (item.id)}
        <div class="sync-choice">
          {#each item.changes as change}
            <h3>{label(change.path)}</h3>
            <dl>
              <div><dt>{t.device}</dt><dd>{display(change.local)}</dd></div>
              <div><dt>{t.account}</dt><dd>{display(change.remote)}</dd></div>
            </dl>
          {/each}
          <div class="studio-account-actions">
            <button type="button" disabled={busy} onclick={() => resolve(item, true)}>{t.useDevice}</button>
            <button type="button" disabled={busy} onclick={() => resolve(item, false)}>{t.useAccount}</button>
          </div>
        </div>
      {/each}
      <button type="button" onclick={() => { open = false; }}>{t.later}</button>
    {/if}
  </section>
{/if}

<style>
  .sync-review, .sync-choice { display: grid; gap: .75rem; min-width: 0; }
  .sync-review > button { justify-self: start; }
  .sync-choice { border-block-start: 1px solid #393939; padding-block-start: .75rem; }
  .sync-choice h3 { margin: 0; overflow-wrap: anywhere; }
  dl { display: grid; grid-template-columns: repeat(auto-fit, minmax(min(100%, 14rem), 1fr)); gap: .75rem; margin: 0; }
  dl div { background: #151515; padding: .75rem; border-radius: .4rem; min-width: 0; }
  dt { font-weight: 700; }
  dd { margin: .25rem 0 0; white-space: pre-wrap; overflow-wrap: anywhere; max-height: 18rem; overflow: auto; }
</style>
