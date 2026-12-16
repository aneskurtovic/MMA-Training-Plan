<script lang="ts">
  import {onMount, untrack} from 'svelte';
  import type {Locale} from '../shell';
  import {profileCopy} from './copy';
  import {
    dateInZone, nextVisit, profileComplete, suggestedProfile, type ClassInput, type PlannerModel, type Profile,
    type ProfileSnapshot, type SetupPath, type Weight,
  } from './model';
  import ProfileBasics from './ProfileBasics.svelte';
  import ProfileClubs from './ProfileClubs.svelte';
  import ProfileQuestionnaire from './ProfileQuestionnaire.svelte';
  import WeightFeature from './WeightFeature.svelte';
  import './profile.css';

  type Route = 'today' | 'plan' | 'ai' | 'profile' | 'weight';
  type Edit = (next: ProfileSnapshot) => boolean;
  let {model, lang, feature, onNavigate, onReady, visitReady = true}: {
    model: PlannerModel;
    lang: Locale;
    feature?: 'profile' | 'weight';
    onNavigate: (route: Route) => void;
    onReady?: (complete: boolean) => void;
    visitReady?: boolean;
  } = $props();

  let snapshot = $state.raw<ProfileSnapshot | null>(null);
  let loadFailed = $state(false);
  let inSetup = $state(false);
  let pending = $state(0);
  let feedback = $state<'saved' | 'failed' | 'alreadyScheduled' | null>(null);
  const profile = $derived(snapshot?.profile ?? null);
  const complete = $derived(profileComplete(profile) && !inSetup);
  const messages = $derived(profileCopy[lang]);
  const paths = ['ai', 'manual', 'tracking'] as const;
  let writes: Promise<unknown> = Promise.resolve();

  $effect(() => { onReady?.(complete); });
  $effect(() => {
    if (visitReady && complete && profile?.timezone) untrack(recordVisit);
  });

  function applySnapshot(state: ProfileSnapshot) {
    if (!snapshot || state.revision >= snapshot.revision) snapshot = state;
  }

  async function refresh() {
    try {
      applySnapshot(await model.load() as ProfileSnapshot);
      loadFailed = false;
    } catch {
      loadFailed = true;
    }
  }

  onMount(() => {
    const localChange = () => { void refresh(); };
    const cloudChange = () => { void refresh().then(recordVisit); };
    window.addEventListener('sylar:local-change', localChange);
    window.addEventListener('sylar:cloud-change', cloudChange);
    document.addEventListener('visibilitychange', recordVisit);
    void refresh();
    return () => {
      window.removeEventListener('sylar:local-change', localChange);
      window.removeEventListener('sylar:cloud-change', cloudChange);
      document.removeEventListener('visibilitychange', recordVisit);
    };
  });

  function write(edit: Edit, announce = true): Promise<boolean> {
    if (announce) {
      pending++;
      feedback = null;
    }
    const work = writes.then(async () => {
      try {
        for (let attempt = 0; attempt < 3; attempt++) {
          const next = await model.load() as ProfileSnapshot;
          if (!edit(next)) {
            applySnapshot(next);
            return false;
          }
          try {
            const saved = await model.commit(next, next.revision);
            applySnapshot(saved as ProfileSnapshot);
            window.dispatchEvent(new CustomEvent('sylar:local-change'));
            if (announce) feedback = 'saved';
            return true;
          } catch (error) {
            if (!(error instanceof Error) || error.message !== 'stale' || attempt === 2) throw error;
          }
        }
      } catch {
        if (announce) feedback = 'failed';
      } finally {
        if (announce) pending--;
      }
      return false;
    });
    writes = work;
    return work;
  }

  function updateProfile(change: Partial<Profile>) {
    return write(next => {
      next.profile = {...(next.profile ?? suggestedProfile()), ...change};
      return true;
    });
  }

  function choosePath(setupPath: SetupPath) {
    inSetup = true;
    void updateProfile({setupPath});
  }

  function progress(change: Partial<Profile>) {
    inSetup = true;
    void updateProfile(change);
  }

  async function saveBasics(change: Partial<Profile>) {
    const onboarding = !complete;
    if (!(await updateProfile(change)) || !onboarding) return;
    inSetup = false;
    feedback = null;
    onNavigate(profile?.setupPath === 'tracking' ? 'today' : 'profile');
  }

  function recordVisit() {
    if (!visitReady || !complete || document.visibilityState !== 'visible' || !profile) return;
    if (!nextVisit(profile.visit, dateInZone(profile.timezone))) return;
    void write(next => {
      if (!next.profile || !profileComplete(next.profile)) return false;
      const visit = nextVisit(next.profile.visit, dateInZone(next.profile.timezone));
      if (!visit) return false;
      next.profile.visit = visit;
      return true;
    }, false);
  }

  async function clearInvitation(update: boolean) {
    const invitation = profile?.visit?.invitationDate;
    const saved = await write(next => {
      const visit = next.profile?.visit;
      if (!visit || visit.invitationDate !== invitation) return false;
      visit.invitationDate = null;
      return true;
    });
    if (saved && update) onNavigate('profile');
  }

  function addClub(name: string) {
    const id = model.uid();
    return write(next => {
      if (!next.profile) return false;
      if (next.profile.memberships.some(club => club.name.toLowerCase() === name.toLowerCase())) return false;
      next.profile.memberships.push({id, name});
      return true;
    });
  }

  function addClass(entry: ClassInput) {
    const commitmentId = model.uid();
    const id = model.uid();
    return write(next => {
      if (!next.profile) return false;
      const timezone = next.profile.timezone;
      const commitment = next.commitments.find(item =>
        item.title.toLowerCase() === entry.title.toLowerCase() && item.membershipId === entry.membershipId);
      const existing = model.readOccurrences(next).some(item => {
        const plan = item.planned;
        return item.status === 'planned'
          && (item.legacy ? plan.activity === 'club' : commitment && item.commitmentId === commitment.id)
          && plan.title.toLowerCase() === entry.title.toLowerCase()
          && plan.timezone === timezone && plan.placement.date === entry.date
          && (plan.placement.kind === 'day' ? !entry.time : plan.placement.time === entry.time);
      });
      if (existing) {
        feedback = 'alreadyScheduled';
        return false;
      }

      const placement = entry.time
        ? {kind: 'exact' as const, date: entry.date, time: entry.time}
        : {kind: 'day' as const, date: entry.date};
      const prescription = {
        title: entry.title, activity: entry.title, category: 'combat-sports' as const, timezone,
        duration: entry.minutes, notes: '', placement,
      };
      if (!commitment) next.commitments.push({id: commitmentId, title: entry.title, membershipId: entry.membershipId});
      next.occurrences.push({
        id, commitmentId: commitment?.id ?? commitmentId, planId: null, status: 'planned',
        original: prescription, planned: structuredClone(prescription),
      });
      return true;
    });
  }

  function saveWeight(entry: Omit<Weight, 'id'>, existingId?: string) {
    const id = existingId ?? model.uid();
    return write(next => {
      if (!next.profile) return false;
      const weights = next.profile.weights;
      const index = weights.findIndex(weight => weight.id === id);
      if (existingId && index < 0) throw new Error('stale');
      const weight = {id, ...entry};
      if (index < 0) weights.push(weight);
      else weights[index] = weight;
      return true;
    });
  }
</script>

{#if loadFailed}
  <section class="athlete-card athlete-feature" role="alert">
    <p>{messages.loadFailed}</p>
    <button type="button" onclick={refresh}>{messages.retry}</button>
  </section>
{:else if !snapshot || (!complete && !visitReady)}
  <p role="status">{messages.loading}</p>
{:else}
  {#if profile?.visit?.invitationDate && complete}
    <section class="athlete-card athlete-feature athlete-return">
      <h2>{messages.returnTitle}</h2>
      <dl>
        <dt>{messages.returnTraining}</dt>
        <dd>{profile.currentTraining?.length ? profile.currentTraining.join(', ') : messages[profile.trainingStatus === 'returning' ? 'returning' : 'getting-started']}</dd>
        {#if profile.questionnaire?.priorities}
          <dt>{messages.returnGoals}</dt>
          <dd>{profile.questionnaire.priorities}</dd>
        {/if}
        {#if snapshot.commitments.length}
          <dt>{messages.returnClasses}</dt>
          <dd>{[...new Set(snapshot.commitments.map(item => item.title))].join(', ')}</dd>
        {/if}
      </dl>
      <div class="athlete-actions">
        <button type="button" disabled={pending > 0} onclick={() => clearInvitation(false)}>{messages.confirmProfile}</button>
        <button type="button" disabled={pending > 0} onclick={() => clearInvitation(true)}>{messages.updateProfile}</button>
        <button type="button" disabled={pending > 0} onclick={() => clearInvitation(false)}>{messages.dismiss}</button>
      </div>
    </section>
  {/if}

  {#if !complete}
    <section class="athlete-feature">
      {#if !profile?.setupPath}
        <h1>{messages.choosePath}</h1>
        <div class="athlete-paths">
          {#each paths as path}
            <button type="button" disabled={pending > 0} onclick={() => choosePath(path)}>
              <strong>{messages[path]}</strong>
              <span>{messages[`${path}Help`]}</span>
            </button>
          {/each}
        </div>
      {:else}
        <h1>{messages.setup}</h1>
        <ProfileBasics {lang} {profile} setup={true} saving={pending > 0} onSave={saveBasics} onProgress={progress} />
      {/if}
    </section>
  {:else if profile && feature === 'profile'}
    <section class="athlete-feature">
      <h1>{messages.profile}</h1>
      {#if profile.setupPath === 'ai' || profile.setupPath === 'manual'}
        <div class="athlete-actions">
          <button class="studio-primary" type="button" onclick={() => onNavigate(profile?.setupPath === 'ai' ? 'ai' : 'plan')}>
            {profile.setupPath === 'ai' ? messages.continueToAI : messages.continueToPlan}
          </button>
        </div>
      {/if}
      <ProfileBasics {lang} {profile} setup={false} saving={pending > 0} onSave={saveBasics} onProgress={progress} />
      <ProfileQuestionnaire {lang} {profile} saving={pending > 0} onSave={questionnaire => { void updateProfile({questionnaire}); }} />
      <ProfileClubs {lang} {profile} commitments={snapshot.commitments} saving={pending > 0} {addClub} {addClass} />
      <div class="athlete-actions">
        <button type="button" onclick={() => onNavigate('weight')}>{messages.weight}</button>
      </div>
    </section>
  {:else if profile && feature === 'weight'}
    <WeightFeature {lang} {profile} saving={pending > 0} onSave={saveWeight} />
  {/if}
  {#if feedback && (feature || !complete || feedback === 'failed')}
    <p class="athlete-feedback" role={feedback === 'failed' ? 'alert' : 'status'}>{messages[feedback]}</p>
  {/if}
{/if}
