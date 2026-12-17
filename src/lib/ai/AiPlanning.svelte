<script lang="ts">
  import {onMount, tick} from 'svelte';
  import type {Locale} from '../shell';
  import {displayDate, occurrenceHash, type Planner} from '../training/planner';
  import PromptBuilder from './PromptBuilder.svelte';
  import {activationCopy} from './activation-copy';
  import {firstWorkout, isPlanRequest, reviewPlan, type PlanningSnapshot} from './activation';
  import {findingMessage} from './reader/copy';
  import type {DraftReview, Finding, PlanRequest} from './contract';

  type Connection = ReturnType<typeof import('../../../planner/account-sync.js').accountSync>;
  let {model, lang, connection}: {model: Planner; lang: Locale; connection: Connection} = $props();
  let snapshot = $state.raw<PlanningSnapshot>();
  let requestId = $state('');
  let selected = $state(false);
  let reply = $state('');
  let inspected = $state.raw<{review: DraftReview; input: string; revision: number}>();
  let busy = $state<'review' | 'approval' | 'discard'>();
  let message = $state<'load' | 'failed' | 'online' | 'pending' | 'stale' | 'invalid' | 'discarded'>();
  let online = $state(true);
  let reviewHeading = $state<HTMLElement>();
  let resultHeading = $state<HTMLHeadingElement>();

  const t = $derived(activationCopy[lang]);
  const requests = $derived((snapshot?.requests.filter(isPlanRequest) ?? []).toReversed());
  const request = $derived(requests.find(item => item.id === requestId) ?? null);
  const approved = $derived(requestId ? snapshot?.plans.find(plan => plan.requestId === requestId) : undefined);
  const workout = $derived(approved && snapshot ? firstWorkout(snapshot, approved.id) : undefined);
  const review = $derived(inspected?.review);
  const dirty = $derived(!!inspected && (inspected.input !== reply || inspected.revision !== snapshot?.revision));
  const canApprove = $derived(!!review?.proposal && !dirty && !review.findings.some(row => row.severity === 'error'));
  const labelDate = (value: string) => displayDate(value, lang, {weekday: undefined, year: 'numeric'});

  function accept(value: PlanningSnapshot) {
    if (!snapshot || snapshot.revision <= value.revision) snapshot = value;
  }

  async function load() {
    return await model.load() as unknown as PlanningSnapshot;
  }

  function select(id: string) {
    selected = true;
    requestId = id;
    const stored = snapshot?.drafts.find(item => item.id === id && item.requestId === id);
    reply = stored ? JSON.stringify(stored.proposal, null, 2) : '';
    inspected = undefined;
    message = undefined;
  }

  async function refresh() {
    try {
      accept(await load());
      if (!selected) select(requests.find(item => !snapshot?.plans.some(plan => plan.requestId === item.id))?.id
        ?? requests[0]?.id ?? '');
      if (inspected && inspected.input === reply && request && snapshot
        && inspected.revision !== snapshot.revision) {
        inspected = {review: reviewPlan(model, snapshot, request, reply), input: reply, revision: snapshot.revision};
      }
      if (message === 'load') message = undefined;
    } catch {
      message = 'load';
    }
  }

  onMount(() => {
    void refresh();
    let connectionChange = 0;
    const updateOnline = async () => {
      const change = ++connectionChange;
      online = false;
      if (!navigator.onLine) return;
      await connection.sync();
      await refresh();
      if (change === connectionChange) online = navigator.onLine;
    };
    void updateOnline();
    const stateEvents = ['sylar:cloud-change', 'sylar:local-change'];
    for (const name of stateEvents) window.addEventListener(name, refresh);
    for (const name of ['online', 'offline']) window.addEventListener(name, updateOnline);
    return () => {
      for (const name of stateEvents) window.removeEventListener(name, refresh);
      for (const name of ['online', 'offline']) window.removeEventListener(name, updateOnline);
    };
  });

  async function saved(value: PlanRequest) {
    await refresh();
    select(value.id);
  }

  async function inspect(event: SubmitEvent) {
    event.preventDefault();
    if (!request || busy) return;
    busy = 'review';
    message = undefined;
    inspected = undefined;
    const raw = reply;
    try {
      if (navigator.onLine) await connection.sync();
      let current = await load();
      accept(current);
      const scope = current.requests.filter(isPlanRequest).find(item => item.id === requestId);
      if (!scope) { message = 'stale'; return; }
      if (current.plans.some(plan => plan.requestId === scope.id)) return;
      const checked = reviewPlan(model, current, scope, raw);
      if (checked.proposal && checked.document) {
        const prior = current.drafts.find(row => row.id === scope.id);
        if (JSON.stringify(prior?.proposal) !== JSON.stringify(checked.document)) {
          const draft = {id: scope.id, requestId: scope.id, title: checked.proposal.title, proposal: checked.document};
          const next = {...current, drafts: [...current.drafts.filter(item => item.id !== scope.id), draft]};
          current = await model.commit(next, current.revision) as unknown as PlanningSnapshot;
          accept(current);
          dispatchEvent(new Event('sylar:local-change'));
        }
      }
      inspected = {review: checked, input: raw, revision: current.revision};
      await tick();
      reviewHeading?.focus();
    } catch (error) {
      message = error instanceof Error && error.message === 'stale' ? 'stale' : 'failed';
    } finally {
      busy = undefined;
    }
  }

  async function discard() {
    if (busy) return;
    busy = 'discard';
    try {
      const current = await load();
      if (current.drafts.some(item => item.id === requestId && item.requestId === requestId)) {
        const drafts = current.drafts.filter(item => item.id !== requestId || item.requestId !== requestId);
        accept(await model.commit({...current, drafts}, current.revision) as unknown as PlanningSnapshot);
        dispatchEvent(new Event('sylar:local-change'));
      }
      reply = '';
      inspected = undefined;
      message = 'discarded';
    } catch {
      message = 'failed';
    } finally {
      busy = undefined;
    }
  }

  async function approve() {
    if (!canApprove || !inspected || busy) return;
    busy = 'approval';
    message = undefined;
    try {
      const result = await connection.approve(requestId, inspected.revision);
      await refresh();
      if (result.code) {
        message = result.code === 'stale' || result.code === 'pending' || result.code === 'online' ? result.code : 'invalid';
      } else {
        inspected = undefined;
        await tick();
        resultHeading?.focus();
      }
    } catch {
      message = 'failed';
    } finally {
      busy = undefined;
    }
  }

  function findingText(row: Finding) {
    if (row.code === 'profileZone' || row.code === 'pastPlan') return t[row.code];
    if (row.code === 'planOverlap') return t.planOverlap(row.values?.[0] ?? '');
    return findingMessage(row, lang);
  }
</script>

<div class="ai-workspace">
  <header>
    <h1>{t.title}</h1>
    <p>{t.intro}</p>
  </header>
  {#if snapshot}
    {#if requests.length}
      <label class="ai-select">
        {t.request}
        <select value={requestId} disabled={!!busy} onchange={(event) => select(event.currentTarget.value)}>
          <option value="">{t.newRequest}</option>
          {#each requests as item (item.id)}
            {@const plan = snapshot.plans.find(row => row.requestId === item.id)}
            <option value={item.id}>{labelDate(item.start)} – {labelDate(item.end)} · {plan?.title ?? item.id.slice(0, 8)}</option>
          {/each}
        </select>
      </label>
    {/if}

    {#if approved}
      <section class="ai-card ai-confirmation">
        <h2 tabindex="-1" bind:this={resultHeading}>{t.approved}</h2>
        <p>{approved.title} · {labelDate(approved.start)} – {labelDate(approved.end)}</p>
        <div class="ai-actions">
          {#if workout}<a class="studio-primary" href={occurrenceHash(workout.id)}>{t.workout}</a>{/if}
          <a class="button" href="#week">{t.week}</a>
        </div>
      </section>
    {:else}
      {#if request}<a class="ai-jump" href="#ai-paste" onclick={(event) => {
        event.preventDefault();
        document.getElementById('ai-reply')?.focus();
      }}>{t.paste} ↓</a>{/if}
      <PromptBuilder {model} {lang} {request} onSaved={saved} />
      <section class="ai-card" id="ai-paste">
        <h2>{t.paste}</h2>
        {#if request}
          <form class="ai-form" onsubmit={inspect}>
            <label for="ai-reply">{t.reply}</label>
            <p id="ai-reply-hint">{t.replyHint}</p>
            <textarea id="ai-reply" aria-describedby="ai-reply-hint" bind:value={reply} rows="8" spellcheck="false" disabled={!!busy}></textarea>
            <div class="ai-actions">
              <button type="submit" disabled={!reply.trim() || !!busy}>{busy === 'review' ? t.check : dirty ? t.refresh : t.review}</button>
              {#if reply || snapshot.drafts.some(item => item.requestId === requestId)}
                <button type="button" onclick={discard} disabled={!!busy}>{t.discard}</button>
              {/if}
            </div>
          </form>
        {:else}
          <p>{t.openRequest}</p>
        {/if}
      </section>
    {/if}
  {/if}

  {#if review && request && !approved}
    <section class="ai-card ai-review">
      <h2 tabindex="-1" bind:this={reviewHeading}>{review.proposal?.title ?? t.findings}</h2>
      {#if review.proposal}
        {@const plan = review.proposal}
        <p>{plan.goal} · {labelDate(plan.start)} – {labelDate(plan.end)} · {request.timezone}</p>
        {#each plan.weeks as week (week.start)}
          {@const bookings = plan.bookings.filter(item => item.planned.placement.date >= week.start && item.planned.placement.date <= week.end)}
          <section class="ai-week">
            <h3>{week.focus}</h3>
            <p>{labelDate(week.start)} – {labelDate(week.end)} · {t.count(new Set(bookings.map(row => row.planned.placement.date)).size, bookings.length)}</p>
            {#if week.priorities.length}<ul>{#each week.priorities as item}<li>{item}</li>{/each}</ul>{/if}
            {#if bookings.length}
              <ul class="ai-bookings">
                {#each bookings as item (item.source + ':' + item.id)}
                  {@const position = item.planned.placement}
                  {@const place = snapshot?.locations.find(row => row.id === item.planned.locationId)?.name}
                  {@const time = position.kind === 'exact' ? position.time : t.anyTime}
                  {@const duration = item.planned.duration === null ? '' : item.planned.duration + ' ' + t.minutes}
                  <li>
                    <strong>{item.planned.title}</strong>
                    <p>{[displayDate(position.date, lang), time, duration, place].filter(Boolean).join(' · ')}</p>
                    <p>{t[item.source]}{item.priority ? ' · ' + t[item.priority] : ''}</p>
                    {#if item.source === 'proposed' && (item.planned.notes || item.planned.steps?.length)}
                      <details>
                        <summary>{t.viewWorkout}</summary>
                        {#if item.planned.notes}<p>{item.planned.notes}</p>{/if}
                        {#if item.planned.steps?.length}
                          <ol>
                            {#each item.planned.steps as step (step.id)}
                              <li>{step.title}{#if step.instructions}<p>{step.instructions}</p>{/if}</li>
                            {/each}
                          </ol>
                        {/if}
                      </details>
                    {/if}
                  </li>
                {/each}
              </ul>
            {:else}
              <p>{t.noBookings}</p>
            {/if}
          </section>
        {/each}
        <details>
          <summary>{t.guidance}</summary>
          <dl class="ai-guide">
            {#each Object.entries(plan.handbook) as [name, text]}
              {#if text.length}
                <dt>{t.handbook[name as keyof typeof t.handbook]}</dt>
                <dd>{Array.isArray(text) ? text.join(', ') : text}</dd>
              {/if}
            {/each}
            {#if plan.phases.length}
              <dt>{t.phases}</dt>
              {#each plan.phases as part}
                <dd>{part.name} · {labelDate(part.start)} – {labelDate(part.end)}</dd>
              {/each}
            {/if}
          </dl>
        </details>
      {/if}
      {#if review.findings.length}
        <ul class="ai-findings" aria-label={t.findings}>
          {#each review.findings as item}
            <li class:attention={item.severity !== 'info'}>
              <strong>{t[item.severity]}</strong> <code>{item.path}</code>
              <p>{findingText(item)}</p>
            </li>
          {/each}
        </ul>
        {@const correction = review.findings.find(item => item.severity === 'error' && item.path !== 'plan.end'
          && !['profileZone', 'planOverlap'].includes(item.code))}
        {#if correction}
          <details>
            <summary>{t.correction}</summary>
            <textarea readonly rows="3" aria-label={t.correction} value={activationCopy[request.language].correct(request.id,
              correction.path + ' · ' + findingMessage(correction, request.language))}></textarea>
          </details>
        {/if}
      {/if}
      {#if dirty}<p role="status">{t.stale}</p>{/if}
      {#if review.proposal}
        {#if !online}<p role="status">{t.online}</p>{/if}
        <div class="ai-actions">
          <button class="studio-primary" type="button" onclick={approve} disabled={!canApprove || !online || !!busy}>
            {busy === 'approval' ? t.approving : t.approve}
          </button>
        </div>
      {/if}
    </section>
  {/if}

  {#if message}
    <div role="status" class="ai-card">
      <p>{t[message]}</p>
      {#if message === 'load'}<button type="button" onclick={refresh}>{t.retry}</button>{/if}
    </div>
  {/if}
</div>

<style>
  .ai-workspace { display: grid; gap: 1rem; max-width: 54rem; min-width: 0; }
  header { display: grid; gap: .35rem; }
  p { margin: 0; color: var(--muted); overflow-wrap: anywhere; }
  h2, h3 { margin: 0; overflow-wrap: anywhere; }
  .ai-select, .ai-form { display: grid; gap: .45rem; font-weight: 600; }
  .ai-select select { width: fit-content; max-width: 100%; min-height: 44px; }
  .ai-jump, .ai-card button, .ai-actions a { min-height: 44px; align-content: center; }
  .ai-jump { justify-self: start; color: var(--accent); }
  .ai-card { display: grid; gap: .75rem; min-width: 0; padding: clamp(.8rem, 2vw, 1.15rem);
    background: var(--panel); border: 1px solid var(--border); border-radius: 14px; }
  .ai-form textarea, details textarea { width: 100%; box-sizing: border-box; font-family: monospace; resize: vertical; }
  .ai-form p { font-weight: normal; }
  .ai-actions { display: flex; flex-wrap: wrap; gap: .5rem; }
  .ai-week { display: grid; gap: .4rem; padding-block-start: .8rem; border-top: 1px solid var(--border); }
  .ai-week ul { margin: .2rem 0; }
  .ai-bookings, .ai-findings { display: grid; gap: .4rem; list-style: none; padding: 0; }
  .ai-bookings > li, .ai-findings li { min-width: 0; display: grid; gap: .2rem; padding: .65rem .75rem; border-radius: 9px;
    border: 1px solid var(--border); overflow-wrap: anywhere; }
  .ai-bookings p, .ai-findings p { font-size: .9rem; white-space: pre-line; }
  .ai-findings .attention { border-inline-start: .2rem solid var(--accent); }
  .ai-guide { display: grid; gap: .4rem; margin: 0; }
  .ai-guide dt { font-weight: 700; }
  .ai-guide dd { margin: 0 0 .4rem; overflow-wrap: anywhere; }
  summary { min-height: 44px; align-content: center; cursor: pointer; }
</style>
