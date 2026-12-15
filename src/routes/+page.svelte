<script lang="ts">
  import {onMount} from 'svelte';
  import {createAuthClient} from 'better-auth/svelte';

  type User = {id: string; name: string};
  type Sync = ReturnType<typeof import('../../planner/account-sync.js').accountSync>;
  let user = $state<User | null>(null);
  let googleReady = $state(false);
  let locale = $state<'en' | 'bs'>('en');
  let syncState = $state('loading');
  let remoteRevision = $state<number | null>(null);
  let canCopy = $state(false);
  let busy = $state(false);
  let failure = $state(false);
  let started = $state(false);
  let sync: Sync | undefined;
  let model: typeof import('../../planner/model.js') | undefined;
  const auth = createAuthClient();
  const sessionKey = 'sylar-tab-account';

  const copy = {
    en: {
      signIn: 'Sign in with Google', signOut: 'Sign out', unavailable: 'Google sign-in setup pending',
      error: 'The account action failed. Try again while online.', offline: 'Offline. Changes stay on this device.',
      syncing: 'Syncing…', synced: 'Account synced', retry: 'Sync unavailable. Changes stay on this device.',
      'signed-out': 'Sign in to resume sync.', loading: 'Checking account…',
      conflict: 'Another device changed your plan. This device’s changes are saved locally.',
      accountCopy: 'Use account copy', keepBackup: 'Download this device’s backup',
      copyGuest: 'Copy guest training into this account',
      confirmGuest: 'Copy this browser’s guest plans and logs into your account?',
      confirmCloud: 'Replace the plans and logs on this device with the account copy?',
      confirmSignOut: 'This device has unsynced changes. Sign in again on this device to sync them.',
      syncNow: 'Sync now',
    },
    bs: {
      signIn: 'Prijavi se putem Googlea', signOut: 'Odjavi se', unavailable: 'Google prijava čeka postavke',
      error: 'Radnja nije uspjela. Pokušaj ponovo uz internetsku vezu.',
      offline: 'Izvan mreže. Izmjene ostaju na ovom uređaju.',
      syncing: 'Sinhronizacija…', synced: 'Račun je sinhronizovan',
      retry: 'Sinhronizacija nije dostupna. Izmjene ostaju na ovom uređaju.',
      'signed-out': 'Prijavi se za nastavak sinhronizacije.', loading: 'Provjera računa…',
      conflict: 'Plan je izmijenjen na drugom uređaju. Izmjene s ovog uređaja sačuvane su lokalno.',
      accountCopy: 'Koristi kopiju s računa', keepBackup: 'Preuzmi kopiju s ovog uređaja',
      copyGuest: 'Kopiraj treninge gosta u ovaj račun',
      confirmGuest: 'Kopirati planove i zapise gosta iz ovog preglednika u tvoj račun?',
      confirmCloud: 'Zamijeniti planove i zapise na ovom uređaju kopijom s računa?',
      confirmSignOut: 'Ovaj uređaj ima nesinhronizovane izmjene. Prijavi se ponovo na njemu da ih sinhronizuješ.',
      syncNow: 'Sinhronizuj sada',
    },
  };
  const messages = $derived(copy[locale]);

  function storedUser(): User | null {
    try {
      return JSON.parse(sessionStorage.getItem(sessionKey) ?? 'null');
    } catch {
      return null;
    }
  }

  function recordUser(account: User | null) {
    try {
      if (account) sessionStorage.setItem(sessionKey, JSON.stringify(account));
      else sessionStorage.removeItem(sessionKey);
    } catch {
      // The planner can still run if tab storage is disabled.
    }
  }

  onMount(() => {
    document.documentElement.dataset.sylarServer = '';
    const observer = new MutationObserver(() => {
      locale = document.documentElement.lang === 'bs' ? 'bs' : 'en';
    });
    observer.observe(document.documentElement, {attributes: true, attributeFilter: ['lang']});

    async function initialize() {
      try {
        const response = await fetch('/api/account', {cache: 'no-store', signal: AbortSignal.timeout(5000)});
        if (!response.ok) throw new Error('Account unavailable');
        const account = await response.json();
        user = account.user;
        googleReady = account.googleReady;
        recordUser(user);
      } catch {
        user = storedUser();
        googleReady = Boolean(user);
        failure = navigator.onLine;
      }

      const modelUrl = '/planner/model.js';
      const syncUrl = '/planner/account-sync.js';
      const illustrationsUrl = '/planner/illustrations.js';
      const timerUrl = '/planner/timer.js';
      const appUrl = '/planner/app.js';
      model = await import(/* @vite-ignore */ modelUrl);
      if (user) {
        model!.useAccountStorage(user.id);
        const {accountSync} = await import(/* @vite-ignore */ syncUrl);
        sync = accountSync(user.id, (status: string, remote: {revision: number} | null, guest: boolean) => {
          syncState = status;
          remoteRevision = remote?.revision ?? null;
          canCopy = Boolean(guest);
          if (status === 'signed-out') {
            recordUser(null);
            if (navigator.onLine) window.location.reload();
          }
        });
      }
      await Promise.all([import(/* @vite-ignore */ illustrationsUrl), import(/* @vite-ignore */ timerUrl)]);
      await import(/* @vite-ignore */ appUrl);
      started = true;
      void sync?.sync();
    }

    const refresh = () => {
      if (document.visibilityState === 'visible') void sync?.sync();
    };
    for (const name of ['online', 'offline', 'sylar:local-change']) window.addEventListener(name, refresh);
    document.addEventListener('visibilitychange', refresh);
    const poll = setInterval(refresh, 30000);
    void initialize().catch(() => { failure = true; });
    return () => {
      clearInterval(poll);
      observer.disconnect();
      for (const name of ['online', 'offline', 'sylar:local-change']) window.removeEventListener(name, refresh);
      document.removeEventListener('visibilitychange', refresh);
      sync?.stop();
    };
  });

  async function action(run: () => Promise<unknown>) {
    busy = true;
    failure = false;
    try {
      await run();
    } catch {
      failure = true;
    } finally {
      busy = false;
    }
  }

  function signIn() {
    void action(async () => {
      const result = await auth.signIn.social({provider: 'google', callbackURL: window.location.href});
      if (result.error) throw result.error;
    });
  }

  function signOut() {
    void action(async () => {
      await sync?.sync();
      const local = await model?.load();
      if (local?.sync?.writeId && !window.confirm(messages.confirmSignOut)) return;
      const result = await auth.signOut();
      if (result.error) throw result.error;
      recordUser(null);
      window.location.reload();
    });
  }

  function downloadBackup() {
    void action(async () => {
      const data = model!.backupData(await model!.load());
      const backup = JSON.stringify({format: 'sylar-mma-backup', version: 1, data}, null, 2);
      const url = URL.createObjectURL(new Blob([backup], {type: 'application/json'}));
      const link = document.createElement('a');
      link.href = url;
      link.download = 'sylar-mma-device-backup.json';
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    });
  }
</script>

<svelte:head>
  <title>Sylar MMA</title>
  <meta name="theme-color" content="#101a17" />
  <link rel="stylesheet" href="/planner/style.css" />
</svelte:head>

<div class="shell">
  <aside class="sidebar">
    <a class="brand" href="#calendar"><span class="brand-icon" aria-hidden="true">S</span><span>SYLAR <b>MMA</b></span></a>
    <nav id="navigation"></nav>
    <a id="reference" class="reference" href="/camp.html">Camp reference</a>
  </aside>
  <div class="workspace">
    <header class="topbar">
      <a class="brand mobile-brand" href="#calendar"><span class="brand-icon" aria-hidden="true">S</span><span>SYLAR <b>MMA</b></span></a>
      <span id="breadcrumb"></span>
      <div class="top-tools">
        <span id="connection" class="connection"></span>
        <label class="sr-only" id="language-label" for="language">Language</label>
        <select id="language"><option value="en">EN</option><option value="bs">BS</option></select>
        {#if started && user}
          <details class="account">
            <summary>{user.name}</summary>
            <div class="account-menu">
              <button type="button" disabled={busy || syncState === 'signed-out'} onclick={() => action(() => sync!.sync())}>{messages.syncNow}</button>
              {#if canCopy}
                <button type="button" disabled={busy} onclick={() => window.confirm(messages.confirmGuest) && action(() => sync!.copyGuest())}>{messages.copyGuest}</button>
              {/if}
              {#if syncState === 'signed-out'}
                <button type="button" disabled={busy} onclick={signIn}>{messages.signIn}</button>
              {:else}
                <button type="button" disabled={busy} onclick={signOut}>{messages.signOut}</button>
              {/if}
            </div>
          </details>
        {:else if started}
          <button type="button" disabled={busy || !googleReady} onclick={signIn}>{googleReady ? messages.signIn : messages.unavailable}</button>
        {/if}
      </div>
    </header>
    {#if user || failure}
      <section class="account-status" aria-live="polite">
        <span>{failure ? messages.error : messages[syncState as keyof typeof messages]}</span>
        {#if syncState === 'conflict' && remoteRevision !== null}
          <button type="button" disabled={busy} onclick={downloadBackup}>{messages.keepBackup}</button>
          <button type="button" disabled={busy} onclick={() => window.confirm(messages.confirmCloud) && action(() => sync!.useAccountCopy(remoteRevision!))}>{messages.accountCopy}</button>
        {/if}
      </section>
    {/if}
    <main id="page" aria-live="off"><span id="calendar"></span></main>
  </div>
</div>
<dialog id="dialog" aria-labelledby="dialog-title"></dialog>
<p class="toast" id="status" role="status" hidden></p>

<style>
  .account {position: relative; max-width: min(160px, 35vw);}
  .account summary {cursor: pointer; padding: .5rem; overflow-wrap: anywhere;}
  .account-menu {
    position: absolute; z-index: 3; top: 100%; right: 0; display: grid; gap: .35rem;
    width: min(245px, 90vw); padding: .5rem; background: var(--panel); border: 1px solid var(--border); border-radius: 8px;
  }
  .account-status {
    display: flex; flex-wrap: wrap; align-items: center; gap: .5rem; padding: .55rem clamp(1rem, 3vw, 2.4rem);
    font-size: .84rem; color: var(--muted); border-bottom: 1px solid var(--border);
  }
  @media (max-width: 740px) {
    .account-status {width: 100%;}
    :global(.topbar) {flex-wrap: wrap;}
  }
</style>
