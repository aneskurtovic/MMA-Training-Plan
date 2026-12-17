<script lang="ts">
  import {onMount} from 'svelte';
  import type {Locale} from './shell';

  type InstallEvent = Event & {prompt(): Promise<unknown>; userChoice: Promise<{outcome: string}>};
  let {lang}: {lang: Locale} = $props();
  let prompt = $state.raw<InstallEvent>();
  let installed = $state(false);
  let ios = $state(false);
  const t = $derived(lang === 'bs' ? {
    label: 'Instaliraj SYLAR',
    ios: 'U Safariju otvori Dijeli pa izaberi Dodaj na početni ekran.',
    browser: 'Otvori meni preglednika i izaberi instalaciju aplikacije ili dodavanje na početni ekran.',
  } : {
    label: 'Install SYLAR',
    ios: 'In Safari, open Share and choose Add to Home Screen.',
    browser: 'Open your browser menu and choose to install the app or add it to your home screen.',
  });
  onMount(() => {
    const display = matchMedia('(display-mode: standalone)');
    const update = () => {
      installed = display.matches || Boolean((navigator as Navigator & {standalone?: boolean}).standalone);
    };
    const installable = (event: Event) => {
      event.preventDefault();
      prompt = event as InstallEvent;
    };
    const completed = () => { installed = true; prompt = undefined; };
    ios = /iPad|iPhone|iPod/.test(navigator.userAgent)
      || navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1;
    update();
    display.addEventListener('change', update);
    window.addEventListener('beforeinstallprompt', installable);
    window.addEventListener('appinstalled', completed);
    return () => {
      display.removeEventListener('change', update);
      window.removeEventListener('beforeinstallprompt', installable);
      window.removeEventListener('appinstalled', completed);
    };
  });
  async function install() {
    const request = prompt;
    prompt = undefined;
    if (!request) return;
    try {
      await request.prompt();
      if ((await request.userChoice).outcome === 'accepted') installed = true;
    } catch {
      // The browser menu remains available if its install prompt closed.
    }
  }
</script>

{#if !installed}
  {#if prompt}
    <button type="button" onclick={install}>{t.label}</button>
  {:else}
    <details class="studio-install">
      <summary>{t.label}</summary>
      <p>{ios ? t.ios : t.browser}</p>
    </details>
  {/if}
{/if}
