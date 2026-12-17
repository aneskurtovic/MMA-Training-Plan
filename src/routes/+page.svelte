<script lang="ts">
  import {onMount, tick} from 'svelte';
  import {createAuthClient} from 'better-auth/svelte';
  import {copy, destinations, featureFor, icons, type Feature, type Locale} from '../lib/shell';
  import ProfileFeature from '../lib/profile/ProfileFeature.svelte';
  import SyncReview, {type SyncConflict} from '../lib/SyncReview.svelte';
  import {offlineDeviceKey, rememberedUser, rememberUser, forgetRememberedAccount, recordAccountStatus, recoverDeletedAccounts, statusPrefix} from '../lib/offline-device';
  import InstallControl from '../lib/InstallControl.svelte';
  import Today from '../lib/training/Today.svelte';
  import Week from '../lib/calendar/Week.svelte';
  import WeeklyReview from '../lib/review/WeeklyReview.svelte';
  import TrainingReminders from '../lib/review/TrainingReminders.svelte';
  import {reminderSettingsKey} from '../lib/review/reminder-time';
  import AiDestination from '../lib/ai/AiDestination.svelte';
  import PlanLibrary from '../lib/plans/PlanLibrary.svelte';
  import { campHold } from '../lib/plans/types';
  import {localDate, type Snapshot} from '../lib/training/planner';
  import '../lib/shell.css';
  import strengthArt from '../../docs/strength.webp';

  type User = {id: string; name: string};
  type Sync = ReturnType<typeof import('../../planner/account-sync.js').accountSync>;
  type SyncStatus = 'loading' | 'syncing' | 'synced' | 'offline' | 'conflict' | 'retry' | 'signed-out';
  let user = $state<User | null>(null);
  let googleReady = $state(false);
  let locale = $state<Locale>('en');
  let hash = $state('');
  let accountState = $state<'loading' | 'ready' | 'failed'>('loading');
  let plannerState = $state<'loading' | 'ready' | 'failed'>('loading');
  let plannerCanWrite = $state(false);
  let profileReady = $state(false);
  let syncState = $state<SyncStatus>('loading');
  let conflicts = $state.raw<SyncConflict[]>([]);
  let remembered = $state(false);
  let trustReady = $state(false);
  let canCopy = $state(false);
  let busy = $state(false);
  let failure = $state(false);
  let authInterrupted = $state(false);
  let recovery = $state(false);
  let deleted = $state(false);
  let deletion = $state<'closed' | 'start' | 'review' | 'retry'>('closed');
  let deletionReady = $state(false);
  let deletionHeading = $state<HTMLElement>();
  let usageView: string;
  let active = false;
  let sync = $state.raw<Sync>();
  let model = $state.raw<typeof import('../../planner/model.js')>();
  const auth = createAuthClient();
  const messages = $derived(copy[locale]);
  const feature = $derived(featureFor(hash));
  const legacyVisible = $derived(hash === '#periods' || hash === '#library' || hash === '#locations' || hash === '#data');
  const profileVisible = $derived(feature === 'profile' && !legacyVisible);

  $effect(() => {
    if (accountState !== 'ready') return;
    const view = user ? feature : 'landing';
    if (usageView === view) return;
    usageView = view;
    if (view === 'landing' || view === 'ai' || view === 'plan') {
      void fetch('/api/usage', {
        method: 'POST', credentials: 'omit', referrerPolicy: 'no-referrer', keepalive: true,
        body: view === 'landing' ? 'landing' : 'planning_open',
      }).catch(() => {});
    }
  });

  function setDevice(account: User | null) {
    rememberUser(account);
    remembered = Boolean(account);
  }

  function forgetDevice() {
    try { setDevice(null); } catch { remembered = false; }
  }

  function setLocale(value: Locale) {
    locale = value;
    document.documentElement.lang = value;
    try {
      localStorage.setItem('mma-lang', value === 'bs' ? 'bos' : 'en');
    } catch {
      // The current page can still change language without local storage.
    }
  }

  async function purgeLocal(id: string) {
    if (user?.id === id) sync?.stop();
    forgetRememberedAccount(id);
    const url = '/planner/model.js';
    const storage: typeof import('../../planner/model.js') = model ?? await import(/* @vite-ignore */ url);
    try { localStorage.removeItem(reminderSettingsKey(id)); } catch {}
    try { sessionStorage.removeItem('sylar-week'); } catch {}
    await storage.purgeAccountStorage(id);
    try { localStorage.removeItem(statusPrefix + id); } catch {}
  }

  async function sessionEnded(id: string) {
    forgetDevice();
    user = null;
    accountState = 'loading';
    const removed = await recoverDeletedAccounts(purgeLocal, id);
    window.location.replace(removed.length ? '/?deleted=1' : '/?signin=recover' + window.location.hash);
  }

  async function mountPlanner(account: User) {
    await tick();
    const modelUrl = '/planner/model.js';
    const syncUrl = '/planner/account-sync.js';
    const illustrationsUrl = '/planner/illustrations.js';
    const timerUrl = '/planner/timer.js';
    const appUrl = '/planner/app.js';
    try {
      const [planner, {accountSync}] = await Promise.all([
        import(/* @vite-ignore */ modelUrl),
        import(/* @vite-ignore */ syncUrl),
        import(/* @vite-ignore */ illustrationsUrl),
        import(/* @vite-ignore */ timerUrl),
      ]);
      if (!active) return;
      model = planner;
      planner.useAccountStorage(account.id);
      const accountConnection: Sync = accountSync(account.id, (status: SyncStatus, review: SyncConflict[] = [], guest = false) => {
        syncState = status;
        conflicts = review;
        canCopy = guest;
        if (status === 'synced' || status === 'conflict') {
          plannerCanWrite = true;
          trustReady = true;
          if (rememberedUser()?.id === account.id) {
            try { setDevice(account); } catch { remembered = false; }
          }
        }
        if (status === 'signed-out') {
          void sessionEnded(account.id);
        }
      });
      sync = accountConnection;
      // Hydrate a fresh browser before any onboarding or visit write can claim revision zero.
      await accountConnection.sync();
      if (!active || syncState === 'signed-out') return;
      const local = await planner.load();
      plannerCanWrite ||= local.revision > 0 || !navigator.onLine;
      await import(/* @vite-ignore */ appUrl);
      if (!active) return;
      plannerState = 'ready';
    } catch {
      sync?.stop();
      if (active) plannerState = 'failed';
    }
  }

  async function initializeAccount() {
    accountState = 'loading';
    let account: User | null;
    try {
      const response = await fetch('/api/account', {cache: 'no-store', signal: AbortSignal.timeout(5000)});
      if (!response.ok) throw new Error('Account unavailable');
      const result = await response.json();
      if (!active) return;
      account = result.user;
      googleReady = result.googleReady;
      deletionReady = Boolean(result.deletionReady);
      if (account && result.statusKey) recordAccountStatus(account.id, result.statusKey);
      void recoverDeletedAccounts(purgeLocal).then(removed => {
        if (removed.length && !account && active) deleted = true;
      });
      if (!account || rememberedUser()?.id !== account.id) forgetDevice();
      remembered = rememberedUser()?.id === account?.id && Boolean(account);
    } catch (error) {
      if (!active) return;
      const unreachable = error instanceof TypeError || (error instanceof DOMException && error.name === 'TimeoutError');
      account = unreachable ? rememberedUser() : null;
      remembered = Boolean(account);
      if (!account) {
        accountState = 'failed';
        return;
      }
    }
    user = account;
    accountState = 'ready';
    if (account) await mountPlanner(account);
  }

  let advancing = false;
  async function advancePlans() {
    if (advancing || !model || !sync || !navigator.onLine || plannerState !== 'ready') return;
    advancing = true;
    try {
      const current = await model.load() as Snapshot;
      const today = localDate(current.profile?.timezone ?? model.timezone);
      if (current.plans.some(plan => plan.status === 'upcoming' && plan.start <= today && !campHold(plan))) {
        await sync.transition({ kind: 'advance' }, current.revision);
      }
    } catch {
      // The next online refresh retries. A changed calendar remains available for review in Plan.
    } finally {
      advancing = false;
    }
  }

  onMount(() => {
    active = true;
    document.documentElement.dataset.sylarServer = '';
    try {
      setLocale(localStorage.getItem('mma-lang') === 'bos' ? 'bs' : 'en');
    } catch {
      setLocale('en');
    }
    const updateRoute = () => { hash = window.location.hash; };
    updateRoute();
    window.addEventListener('hashchange', updateRoute);
    const query = new URL(window.location.href).searchParams;
    recovery = query.get('signin') === 'recover';
    authInterrupted = query.get('signin') === 'retry';
    deleted = query.has('deleted');
    if (query.get('delete') === 'review') deletion = 'review';
    if (query.get('delete') === 'retry') deletion = 'retry';

    const lockIfUntrusted = () => {
      if (user && !navigator.onLine && rememberedUser()?.id !== user.id) {
        sync?.stop();
        window.location.reload();
        return true;
      }
      return false;
    };
    const refresh = () => {
      if (!lockIfUntrusted() && plannerState === 'ready' && document.visibilityState === 'visible') {
        void sync?.sync().then(advancePlans);
      }
    };
    const deviceChanged = (event: StorageEvent) => {
      if (user && event.key === statusPrefix + user.id && event.newValue === null) {
        sync?.stop();
        window.location.replace('/?deleted=1');
        return;
      }
      if (event.key !== offlineDeviceKey) return;
      remembered = Boolean(user && rememberedUser()?.id === user.id);
      lockIfUntrusted();
    };
    window.addEventListener('storage', deviceChanged);
    for (const name of ['online', 'offline', 'sylar:local-change']) window.addEventListener(name, refresh);
    document.addEventListener('visibilitychange', refresh);
    const poll = setInterval(refresh, 30000);
    void initializeAccount().then(advancePlans);
    return () => {
      active = false;
      clearInterval(poll);
      window.removeEventListener('storage', deviceChanged);
      window.removeEventListener('hashchange', updateRoute);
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

  async function googleSignIn() {
    const root = new URL('/', window.location.origin);
    const callback = new URL(root);
    callback.hash = window.location.hash;
    root.searchParams.set('signin', 'retry');
    const result = await auth.signIn.social({
      provider: 'google', requestSignUp: true, callbackURL: callback.href, errorCallbackURL: root.href,
    });
    if (result.error) throw result.error;
  }

  function signIn() {
    authInterrupted = false;
    void action(googleSignIn);
  }

  function signOut(switchAccount = false) {
    void action(async () => {
      let pending = true;
      try {
        await sync?.sync();
        if (model) {
          const local = await model.load();
          pending = Boolean(local.sync?.writeId || local.sync?.conflicts?.length);
        }
      } catch {
        // Signing out must stay available when local storage is unreadable.
      }
      if (pending && !window.confirm(messages.confirmSignOut)) return;
      const result = await auth.signOut();
      if (result.error) throw result.error;
      sync?.stop();
      forgetDevice();
      if (switchAccount) {
        user = null;
        try {
          await googleSignIn();
        } catch {
          window.location.replace('/?signin=retry');
        }
      } else window.location.replace('/');
    });
  }

  $effect(() => {
    if (deletion === 'review' && deletionHeading) deletionHeading.focus();
  });

  function verifyDeletion() {
    void action(async () => {
      const response = await fetch('/api/account/reauth', {
        method: 'POST', headers: {'x-sylar-account': user!.id}, cache: 'no-store',
      });
      if (!response.ok) throw new Error('Google verification unavailable');
      const result = await response.json();
      window.location.assign(result.url);
    });
  }

  function cancelDeletion() {
    void action(async () => {
      if (deletionReady) {
        const response = await fetch('/api/account/reauth', {method: 'DELETE'});
        if (!response.ok) throw new Error('Could not cancel verification');
      }
      deletionReady = false;
      deletion = 'closed';
      history.replaceState(null, '', '/#profile');
    });
  }

  function deleteAccount() {
    if (!user || !deletionReady || deletion !== 'review') return;
    const id = user.id;
    void action(async () => {
      const response = await fetch('/api/account', {method: 'DELETE', headers: {'x-sylar-account': id}});
      if (!response.ok) {
        if (response.status === 403) {
          deletion = 'retry';
          deletionReady = false;
          return;
        }
        throw new Error('Deletion unavailable');
      }
      sync?.stop();
      user = null;
      await purgeLocal(id).catch(() => {});
      window.location.replace('/?deleted=1');
    });
  }

  function skipToContent(event: MouseEvent) {
    event.preventDefault();
    document.getElementById('app-content')?.focus();
  }

  function navigate(route: Feature) {
    window.location.hash = route;
  }
</script>

<svelte:head>
  <title>SYLAR</title>
  <meta name="description" content={messages.description} />
  <meta name="theme-color" content="#0b0b0b" />
  <link rel="stylesheet" href="/planner/style.css" />
  <link rel="manifest" href="/pwa/manifest.webmanifest" />
  <link rel="icon" type="image/png" href="/pwa/icon-192.png" />
  <link rel="apple-touch-icon" href="/pwa/icon-192.png" />
</svelte:head>

{#snippet brand()}
  <svg aria-hidden="true" viewBox="0 0 31 24" fill="currentColor"><path d="M9 1H31L26 7H5ZM4 9H24L27 15H7ZM5 17H26L21 23H0Z"/></svg>
  <span>SYLAR</span>
{/snippet}

{#snippet icon(name: Feature)}
  <svg aria-hidden="true" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.65" stroke-linecap="round" stroke-linejoin="round">
    <path d={icons[name]} />
  </svg>
{/snippet}

{#snippet language()}
  <label class="sr-only" id="language-label" for="language">{messages.language}</label>
  <select id="language" value={locale} onchange={(event) => setLocale(event.currentTarget.value === 'bs' ? 'bs' : 'en')}>
    <option value="en" lang="en">English</option>
    <option value="bs" lang="bs">Bosanski</option>
  </select>
{/snippet}

<a class="studio-skip" href="#app-content" onclick={skipToContent}>{messages.skip}</a>
{#if !user}
  <div class="studio-landing">
    <header class="studio-header">
      <span class="studio-brand">{@render brand()}</span>
      {@render language()}
    </header>
    <main class="studio-landing-main" id="app-content" tabindex="-1">
      <section class="studio-entry">
        <h1>{messages.headline}</h1>
        <p>{messages.description}</p>
        <div class="studio-entry-action">
          <button class="studio-google" type="button" disabled={busy || accountState !== 'ready' || !googleReady} onclick={signIn}>
            <svg aria-hidden="true" viewBox="0 0 48 48">
              <path fill="#4285f4" d="M43.6 24.5c0-1.4-.1-2.7-.4-4H24v7.6h11c-.5 2.5-1.9 4.6-4 6v5h6.5c3.8-3.5 6.1-8.6 6.1-14.6Z"/>
              <path fill="#34a853" d="M24 44c5.4 0 9.9-1.8 13.5-4.9l-6.5-5a12.3 12.3 0 0 1-18.4-6H6v5.1A20 20 0 0 0 24 44Z"/>
              <path fill="#fbbc05" d="M12.6 28.1a12 12 0 0 1 0-8.2v-5.1H6a20 20 0 0 0 0 18.4l6.6-5.1Z"/>
              <path fill="#ea4335" d="M24 11.9c2.9 0 5.5 1 7.6 3l5.7-5.7A19.1 19.1 0 0 0 24 4 20 20 0 0 0 6 14.8l6.6 5.1A12 12 0 0 1 24 11.9Z"/>
            </svg>
            {messages.signIn}
          </button>
          {#if recovery}<p role="status">{messages.recovery}</p>{/if}
          {#if deleted}<p role="status">{messages.deleted}</p>{/if}
          {#if accountState === 'loading'}
            <p role="status">{messages.loading}</p>
          {:else if accountState === 'failed'}
            <p role="alert">{messages.checkFailed}</p>
            <button type="button" onclick={initializeAccount}>{messages.tryAgain}</button>
          {:else if !googleReady}
            <p role="status">{messages.unavailable}</p>
          {:else if authInterrupted || failure}
            <p role="alert">{messages.signInFailed}</p>
          {/if}
          <InstallControl lang={locale} />
        </div>
      </section>
      <div class="studio-landing-art" aria-hidden="true">
        <img src={strengthArt} alt="" width="1100" height="850" fetchpriority="high" />
      </div>
    </main>
  </div>
{:else}
  <div class="studio-app">
    <aside class="studio-sidebar">
      <a class="studio-brand" href="#today">{@render brand()}</a>
      <nav class="studio-navigation" aria-label={messages.navigation}>
        {#each destinations as destination}
          <a href={'#' + destination} aria-current={feature === destination ? 'page' : undefined}>
            {@render icon(destination)}
            <span>{messages[destination]}</span>
          </a>
        {/each}
      </nav>
    </aside>
    <div class="studio-workspace">
      <header class="studio-header">
        <a class="studio-brand studio-mobile-brand" href="#today">{@render brand()}</a>
        <div class="studio-top-tools">
          <a class="studio-icon-link" href="#weight" aria-label={messages.weight} aria-current={feature === 'weight' ? 'page' : undefined}>
            {@render icon('weight')}
            <span>{messages.weight}</span>
          </a>
          <a class="studio-icon-link" href="#profile" aria-label={messages.profile} aria-current={feature === 'profile' ? 'page' : undefined}>
            {@render icon('profile')}
            <span>{messages.profile}</span>
          </a>
        </div>
      </header>

      {#if plannerState === 'failed'}
        <div class="studio-status" role="alert">
          <span>{messages.plannerFailed}</span>
          <button type="button" onclick={() => window.location.reload()}>{messages.tryAgain}</button>
        </div>
      {:else}
        <div class="studio-status" role="status">
          <span class="studio-sync-marker" class:synced={syncState === 'synced'} aria-hidden="true"></span>
          <span>{failure ? messages.error : messages[syncState]}</span>
          {#if syncState === 'retry' && plannerState === 'ready'}
            <button type="button" disabled={busy} onclick={() => action(() => sync!.sync())}>{messages.tryAgain}</button>
          {/if}
        </div>
      {/if}

      <main class="studio-content" id="app-content" tabindex="-1">
        <SyncReview items={conflicts} lang={locale} busy={busy || syncState === 'offline' || syncState === 'syncing'}
          resolve={(item, local) => action(() => sync!.resolve(item, local))} />
        {#if model && plannerState === 'ready'}
          {#if profileReady && feature === 'today' && !hash.startsWith('#today:')}
            <TrainingReminders {model} lang={locale} account={user.id} settings={false} />
          {/if}
          <div data-sylar-feature={profileVisible || feature === 'weight' ? feature : undefined}>
            <ProfileFeature {model} lang={locale}
              feature={profileVisible ? 'profile' : feature === 'weight' ? 'weight' : undefined}
              visitReady={plannerCanWrite} onReady={(ready) => { profileReady = ready; }} onNavigate={navigate} />
          </div>
          {#if profileReady}
            <section data-sylar-feature="today" hidden={feature !== 'today'}>
              {#if feature === 'today' && !hash.startsWith('#today:')}<WeeklyReview {model} lang={locale} account={user!.id} />{/if}
              <Today {model} lang={locale} />
            </section>
            <section data-sylar-feature="week" hidden={feature !== 'week'}>
              <Week {model} lang={locale}>
                {#snippet review(weekStart)}
                  {#key weekStart}{#if model}<WeeklyReview {model} lang={locale} account={user!.id} {weekStart} />{/if}{/key}
                {/snippet}
              </Week>
            </section>
          {/if}
          {#if profileReady && feature === 'ai' && sync}
            <section data-sylar-feature="ai"><AiDestination {model} lang={locale} connection={sync} {hash} /></section>
          {/if}
          {#if profileReady && feature === 'plan' && !legacyVisible && sync}
            <section data-sylar-feature="plan"><PlanLibrary {model} lang={locale} connection={sync} {hash} /></section>
          {/if}
        {/if}

        <section class="studio-feature studio-profile" hidden={!profileVisible}>
          <div class="studio-card">
            <h2>{messages.account}</h2>
            <p>{user.name}</p>
            <div class="studio-account-actions">
              <button type="button" disabled={busy || plannerState !== 'ready' || syncState === 'signed-out'} onclick={() => action(() => sync!.sync())}>{messages.syncNow}</button>
              {#if canCopy}
                <button type="button" disabled={busy} onclick={() => window.confirm(messages.confirmGuest) && action(() => sync!.copyGuest())}>{messages.copyGuest}</button>
              {/if}
              <button type="button" disabled={busy} onclick={() => signOut()}>{messages.signOut}</button>
              {#if googleReady}<button type="button" disabled={busy} onclick={() => signOut(true)}>{messages.switchAccount}</button>{/if}
            </div>
            <label class="studio-device-option">
              <input type="checkbox" checked={remembered} disabled={busy || (!remembered && (!trustReady || (syncState !== 'synced' && syncState !== 'conflict')))}
                onchange={(event) => {
                  const checked = event.currentTarget.checked;
                  void action(async () => setDevice(checked ? user : null));
                }} />
              {messages.rememberDevice}
            </label>
            <p>{messages.rememberHelp}</p>
            {@render language()}
            <InstallControl lang={locale} />
            {#if deletion === 'closed'}
              <button type="button" class="studio-delete" disabled={busy || !googleReady} onclick={() => { deletion = 'start'; }}>{messages.deleteAccount}</button>
            {:else}
              <section class="studio-delete-review" aria-labelledby="delete-heading">
                <h3 id="delete-heading" bind:this={deletionHeading} tabindex="-1">{messages.deleteAccount}</h3>
                <p>{messages.deleteDetails}</p>
                {#if deletion === 'retry' || (deletion === 'review' && !deletionReady)}
                  <p role="alert">{messages.verifyAgain}</p>
                {/if}
                <div class="studio-account-actions">
                  {#if deletion === 'review' && deletionReady}
                    <button class="studio-delete" type="button" disabled={busy} onclick={deleteAccount}>{messages.permanentDelete}</button>
                  {:else}
                    <button type="button" disabled={busy || !googleReady} onclick={verifyDeletion}>{messages.verifyGoogle}</button>
                  {/if}
                  <button type="button" disabled={busy} onclick={cancelDeletion}>{messages.cancel}</button>
                </div>
              </section>
            {/if}
          </div>
          {#if profileVisible && model && profileReady}
            <TrainingReminders {model} lang={locale} account={user.id} settings />
          {/if}
          <details class="studio-card">
            <summary>{messages.plannerTools}</summary>
            <nav id="navigation" aria-label={messages.plannerTools}></nav>
            <a id="reference" href={locale === 'bs' ? '/camp.html?lang=bos' : '/camp.html'}>{messages.campReference}</a>
          </details>
        </section>

        <!-- The legacy renderer owns these contents. Keep the element mounted when a shell feature opens. -->
        <div id="page" data-sylar-feature={legacyVisible ? feature : undefined}
          hidden={!legacyVisible || !profileReady || plannerState !== 'ready'}></div>
      </main>
    </div>
    <dialog id="dialog" aria-labelledby="dialog-title"></dialog>
    <p class="toast" id="status" role="status" hidden></p>
  </div>
{/if}
