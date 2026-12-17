<script lang="ts">
  import {workspaceCopy} from '../ai/workspace-copy';
  import { onMount, tick } from 'svelte';
  import type { Locale } from '../shell';
  import { formText } from '../calendar/schedule';
  import { displayDate, localDate, occurrenceHash, type Category, type Occurrence, type Planner, type Snapshot } from '../training/planner';
  import { copy as trainingCopy } from '../training/copy';
  import { planCopy } from './copy';
  import { campCopy } from './camp-copy';
  import CalendarChanges from './CalendarChanges.svelte';
  import { contentOf, editableWorkouts, obligationState, previewTransition, revisionBaseline, type Transition } from './lifecycle';
  import PlanEditor from './PlanEditor.svelte';
  import { planReport } from './report';
  import { campHold, holdsDate, manualProposal, type Draft, type ManualProposal, type SavedPlan } from './types';
  import './plan.css';

  type Connection = Pick<ReturnType<typeof import('../../../planner/account-sync.js').accountSync>, 'transition'>;
  type Review = { command: Transition; revision: number; date: string; result: ReturnType<typeof previewTransition> };
  let { model, lang, connection, hash }: { model: Planner; lang: Locale; connection: Connection; hash: string } = $props();
  let snapshot = $state.raw<Snapshot>();
  let clock = $state(new Date());
  let online = $state(false);
  let selected = $state('');
  let creating = $state(false);
  let copySource = $state.raw<{ plan: SavedPlan; mode: 'repeat' | 'continue' }>();
  let pauseOpen = $state(false);
  let openEnded = $state(false);
  let review = $state.raw<Review>();
  let busy = $state(false);
  let notice = $state('');
  let detailWeek = $state('');
  let selectedGoal = $state(false);
  let selectedResults = $state(false);
  let heading: HTMLHeadingElement;
  const t = $derived(planCopy[lang]);
  const camp = $derived(campCopy[lang]);
  const today = $derived(localDate(snapshot?.profile?.timezone ?? model.timezone, clock));
  const current = $derived(snapshot?.plans.find(plan => plan.id === selected));
  const draft = $derived(snapshot?.drafts.find(row => row.id === selected));
  const proposal = $derived(draft && manualProposal(draft));
  const drafts = $derived(snapshot?.drafts.filter(row => manualProposal(row)) ?? []);
  const groups = ['active', 'upcoming', 'archived'] as const;
  const date = (value: string) => displayDate(value, lang, { year: 'numeric' });
  const thisWeek = $derived(detailWeek || model.monday(current
    ? today < current.start ? current.start : today > current.end ? current.end : today
    : today));
  const phase = $derived(current?.phases?.find(row => model.inRange(today, row.start, row.end)));
  const postponed = $derived(current && current.status !== 'archived' ? campHold(current) : undefined);
  const hold = $derived(postponed ?? current?.suspensions?.filter(row => !row.resumed).at(-1));
  const onHold = $derived(hold && (hold.end === null || hold.end >= today));
  const report = $derived(snapshot && current && current.status !== 'upcoming' ? planReport(model, snapshot, current, today) : undefined);
  const weekRows = $derived(snapshot && current ? (model.readOccurrences(snapshot, { start: thisWeek, end: model.shift(thisWeek, 6) }) as Occurrence[])
    .filter(row => row.status !== 'removed' && (row.planId === current?.id || current?.classOccurrenceIds?.includes(row.id))
      && model.inRange(row.planned.placement.date, thisWeek, model.shift(thisWeek, 6))) : []);
  $effect(() => {
    const linked = /^#plan:([\w:-]{1,128})$/.exec(hash)?.[1];
    if (linked) select(linked);
  });

  async function refresh() {
    snapshot = await model.load() as Snapshot;
    clock = new Date();
    online = navigator.onLine;
  }

  onMount(() => {
    const events = ['sylar:local-change', 'sylar:cloud-change', 'online', 'offline'];
    const update = () => { void refresh(); };
    for (const event of events) window.addEventListener(event, update);
    const timer = setInterval(update, 30000);
    update();
    return () => {
      clearInterval(timer);
      for (const event of events) window.removeEventListener(event, update);
    };
  });

  function select(id: string) {
    selected = id;
    creating = false;
    copySource = undefined;
    review = undefined;
    detailWeek = '';
    pauseOpen = false;
    selectedGoal = false;
    selectedResults = false;
    notice = '';
    void tick().then(() => heading?.focus());
  }

  function failure(error: unknown) {
    const code = error instanceof Error ? error.message : error;
    notice = t.errors[code as keyof typeof t.errors] ?? t.errors.invalid;
  }

  async function save(edit: (state: Snapshot) => void) {
    if (!snapshot || busy) return false;
    busy = true;
    try {
      const next = structuredClone(snapshot);
      edit(next);
      snapshot = await model.commit(next, snapshot.revision) as Snapshot;
      dispatchEvent(new Event('sylar:local-change'));
      notice = t.saved;
      return true;
    } catch (error) {
      failure(error);
      await refresh();
      return false;
    } finally {
      busy = false;
    }
  }

  async function putDraft(id: string, value: ManualProposal) {
    return save(next => {
      const row: Draft = { id, title: value.title, requestId: null, proposal: value };
      const existing = next.drafts.findIndex(item => item.id === id);
      if (existing < 0) next.drafts.push(row);
      else next.drafts[existing] = row;
    });
  }

  function create(event: SubmitEvent) {
    event.preventDefault();
    const data = new FormData(event.currentTarget as HTMLFormElement);
    const [title, goal, start, end] = ['title', 'goal', 'start', 'end'].map(key => formText(data, key));
    if (!title || !goal || !model.isDate(start) || !model.isDate(end) || start < today || end < start) {
      failure('dates');
      return;
    }
    const value: ManualProposal = { kind: 'manual-plan', title, goal, start, end, weeks: [], workouts: [] };
    if (copySource) {
      const { plan, mode } = copySource;
      value.source = { id: plan.id, mode };
      value.handbook = plan.handbook;
      if (mode === 'repeat' && snapshot) {
        const offset = Math.round((Date.parse(start) - Date.parse(plan.start)) / 86400000);
        const shiftRange = <T extends { start: string; end: string }>(row: T) => ({
          ...row, start: model.shift(row.start, offset), end: model.shift(row.end, offset),
        });
        value.phases = plan.phases?.map(shiftRange).filter(row => row.end <= end);
        value.weeks = (plan.weeks ?? []).map(shiftRange).filter(row => row.end <= end);
        value.workouts = snapshot.occurrences.filter(row => row.planId === plan.id && row.status !== 'removed').flatMap(row => {
          const placement = row.planned.placement;
          const shifted = model.shift(placement.date, offset);
          const date = placement.kind === 'week' ? model.monday(shifted) : shifted;
          return date <= end && (placement.kind === 'week' ? model.shift(date, 6) : date) >= start
            ? [{ id: model.uid(), planned: { ...row.planned, placement: { ...placement, date } }, priority: row.priority ?? 'essential' }]
            : [];
        });
        const commitments = new Set((plan.classOccurrenceIds ?? []).map(id =>
          (model.findOccurrence(snapshot!, id) as Occurrence | undefined)?.commitmentId).filter(Boolean));
        value.classOccurrenceIds = (model.readOccurrences(snapshot, { start, end }) as Occurrence[])
          .filter(row => row.commitmentId && commitments.has(row.commitmentId) && row.status === 'planned'
            && model.inRange(row.planned.placement.date, start, end)).map(row => row.id);
      }
    }
    const id = model.uid();
    void putDraft(id, value).then(saved => { if (saved) select(id); });
  }

  function edit(plan: SavedPlan) {
    if (!snapshot) return;
    const baseline = revisionBaseline(snapshot, plan);
    const existing = drafts.find(row => {
      const draft = manualProposal(row);
      return draft?.source?.id === plan.id && draft.source.mode === 'revise'
        && JSON.stringify(baseline) === JSON.stringify(draft.baseline);
    });
    if (existing) { select(existing.id); return; }
    const id = model.uid();
    const value: ManualProposal = { ...contentOf(plan), kind: 'manual-plan', source: { id: plan.id, mode: 'revise' },
      baseline, weeks: plan.weeks ?? [],
      workouts: editableWorkouts(model, snapshot, plan, today)
        .map(row => ({ id: row.id, planned: row.planned, priority: row.priority ?? 'essential' })) };
    void putDraft(id, value).then(saved => { if (saved) select(id); });
  }

  function inspect(command: Transition) {
    if (!snapshot) return;
    try {
      const result = previewTransition(model, snapshot, command, today, model.uid);
      review = { command, revision: snapshot.revision, date: today, result };
      notice = '';
    } catch (error) {
      review = undefined;
      failure(error);
    }
  }

  async function confirm() {
    if (!review || busy) return;
    busy = true;
    const { command, revision, date, result } = review;
    try {
      const saved = await connection.transition(command, revision, result.findings.map(row => row.key), date);
      if (saved.saved) {
        await refresh();
        select(result.target?.id ?? '');
        notice = t.saved;
      } else {
        if (saved.code === 'stale') review = undefined;
        failure(saved.code);
        await refresh();
      }
    } catch {
      failure(navigator.onLine ? 'pending' : 'online');
    } finally {
      busy = false;
    }
  }

  function pause(event: SubmitEvent) {
    event.preventDefault();
    if (!current) return;
    const form = new FormData(event.currentTarget as HTMLFormElement);
    inspect({ kind: 'pause', planId: current.id, start: formText(form, 'start'), end: openEnded ? null : formText(form, 'end') });
  }

  function status(plan: SavedPlan) {
    if (plan.ended) return t[plan.ended.reason];
    if (plan.competition && campHold(plan)) return camp.postponed;
    if (plan.status === 'active' && plan.suspensions?.some(row => holdsDate(row, today))) return t.paused;
    return t[plan.status];
  }

  async function saveReflection(event: SubmitEvent) {
    event.preventDefault();
    if (!snapshot || !current || busy) return;
    const form = new FormData(event.currentTarget as HTMLFormElement);
    const reflection = {result: formText(form, 'result'), lesson: formText(form, 'lesson'), notes: formText(form, 'notes')};
    busy = true;
    try {
      const result = await connection.transition({kind: 'reflect', planId: current.id, reflection}, snapshot.revision);
      if (result.saved) { await refresh(); notice = t.saved; }
      else { failure(result.code); await refresh(); }
    } catch {
      failure(navigator.onLine ? 'pending' : 'online');
    } finally {
      busy = false;
    }
  }

  const formatBooking = (row: Occurrence) => {
    const placement = row.planned.placement;
    const timing = placement.kind === 'exact' ? placement.time
      : placement.kind === 'window' ? placement.start + '–' + placement.end : t[placement.kind];
    return row.planned.title + ' · ' + date(placement.date) + ' · ' + timing;
  };

  async function copySummary() {
    if (!current || !report) return;
    try {
      await navigator.clipboard.writeText([
        current.title,
        ...(selectedGoal && current.goal ? [t.goal + ' — ' + current.goal] : []),
        ...(selectedResults ? [
          t.planned + ' ' + report.planned,
          t.done + ' ' + report.completed,
          t.partial + ' ' + report.partial,
          t.misses + ' ' + report.missed,
          t.actualMinutes + ' ' + report.minutes,
        ] : []),
      ].join('\n'));
      notice = t.saved;
    } catch {
      failure('invalid');
    }
  }
</script>

<div class="plan-shell plan-stack" aria-busy={busy}>
  <header class="plan-row">
    <h2 tabindex="-1" bind:this={heading}>{t.heading}</h2>
    {#if selected || creating}<button type="button" onclick={() => select('')}>{t.back}</button>{/if}
  </header>
  {#if notice}<p class="plan-message" role="status">{notice}</p>{/if}
  {#if snapshot}
    {#if review}
      {@const target = review.result.target}
      {@const prior = snapshot.plans.find(row => row.id === target?.id)}
      <article class="studio-card plan-stack">
        <h3>{review.command.kind === 'publish'
          ? review.command.replaceId ? t.newIdentity : proposal?.source?.mode === 'revise' ? t.keepIdentity : t.reviewDraft
          : review.command.kind === 'pause' && review.command.reason === 'camp-hold' ? camp.postpone
            : review.command.kind === 'end' && review.command.reason === 'cancelled' && target?.competition ? camp.cancelCamp
              : review.command.kind === 'confirmDate' ? camp.confirmDate : t.confirm}</h3>
        {#if target}
          <p><strong>{target.title}</strong> · {date(target.start)} – {date(target.end)}</p>
          {#if target.goal}<p>{t.goal} · {target.goal}</p>{/if}
          {#if prior?.goal && prior.goal !== target.goal}<p>{t.revision} · {prior.goal}</p>{/if}
          {#if prior && prior.end !== target.end}<p>{t.end} · {date(prior.end)} → {date(target.end)}</p>{/if}
          {#if target.competition}
            <p>{camp.date} · {date(target.competition.date)} · {camp[target.competition.dateStatus]}</p>
            {#if prior?.competition && prior.competition.date !== target.competition.date}
              <p>{camp.pastDate} · {date(prior.competition.date)}</p>
            {/if}
          {/if}
          {#if target.ended}<p>{t[target.ended.reason]} · {date(target.ended.effective)}</p>{/if}
          {#if prior?.phases?.length && JSON.stringify(prior.phases) !== JSON.stringify(target.phases)}
            <details><summary>{camp.previousPhases}</summary><ul>{#each prior.phases as row}<li>{row.name} · {date(row.start)} – {date(row.end)}</li>{/each}</ul></details>
          {/if}
          {#if target.phases?.length}<ul>{#each target.phases as row}<li>{row.name} · {date(row.start)} – {date(row.end)}</li>{/each}</ul>{/if}
          {#if target.handbook}
            <details><summary>{t.handbook}</summary>
              <dl>{#each Object.entries(target.handbook) as [key, value]}
                {#if value.length}<dt>{t[key as keyof typeof target.handbook]}</dt><dd>{Array.isArray(value) ? value.join(', ') : value}</dd>{/if}
              {/each}</dl>
            </details>
          {/if}
          {#if target.classOccurrenceIds?.length}
            <details><summary>{t.classReferences} · {target.classOccurrenceIds.length}</summary>
              <ul>{#each target.classOccurrenceIds as id (id)}
                {@const item = model.findOccurrence(snapshot, id) as Occurrence | undefined}
                <li>{item ? formatBooking(item) : t.classWarning}</li>
              {/each}</ul>
            </details>
          {/if}
        {/if}
        {#if review.command.kind === 'publish' && review.command.replaceId}
          <p>{t.cutover}</p>
          {@const outgoing = snapshot.plans.find(row => row.id === (review?.command.kind === 'publish' ? review.command.replaceId : ''))}
          {#if outgoing}
            <p>{outgoing.title} · {outgoing.goal ?? ''} · {date(outgoing.start)} – {date(outgoing.end)}</p>
            {#if outgoing.phases?.length}<ul>{#each outgoing.phases as row}<li>{row.name} · {date(row.start)} – {date(row.end)}</li>{/each}</ul>{/if}
          {/if}
        {/if}
        {#if review.command.kind === 'pause'}
          <p>{date(review.command.start)}{review.command.end ? ' – ' + date(review.command.end)
            : review.command.reason === 'camp-hold' ? '' : ' – ' + t.ongoing}</p>
        {/if}
        {#if review.command.kind === 'pause' && review.command.reason === 'camp-hold'}<p>{camp.holdHelp}</p>{/if}
        {#if review.command.kind === 'publish' && review.command.releaseSuspensionId}<p>{camp.releaseHelp}</p>{/if}
        <CalendarChanges changes={review.result.changes} findings={review.result.findings} {lang} />
        {#if target?.competition && review.command.kind === 'end' && review.command.reason === 'cancelled'}
          <p>{camp.independent}</p>
          {@const classes = (model.readOccurrences(snapshot, {start: today, end: target.end}) as Occurrence[])
            .filter(row => row.commitmentId && row.status === 'planned' && model.inRange(row.planned.placement.date, today, target.end))}
          {#if classes.length}<details open><summary>{t.classTitle}</summary><ul>{#each classes as item (item.id)}<li>{formatBooking(item)}</li>{/each}</ul></details>{/if}
        {/if}
        {#if review.result.blocked?.length}
          <p class="plan-message">{t.errors.overlap}</p>
          <ul>{#each review.result.blocked as other (other.id)}
            <li>{other.title} · {date(other.start)} – {date(other.end)}</li>
          {/each}</ul>
        {/if}
        {#if !online}<p>{t.errors.online}</p>{/if}
        <div class="plan-actions">
          <button class="studio-primary" type="button" disabled={!online || busy || Boolean(review.result.blocked?.length)} onclick={confirm}>{review.command.kind === 'publish'
            ? review.command.releaseSuspensionId ? camp.release : proposal?.source?.mode === 'revise' ? t.approveEdit
              : target?.status === 'upcoming' ? t.queue : t.publish : t.confirm}</button>
          <button type="button" onclick={() => { review = undefined; }}>{t.close}</button>
        </div>
      </article>
    {:else if creating}
      <form class="studio-card plan-stack" onsubmit={create}>
        <h3>{copySource ? t[copySource.mode] : t.create}</h3>
        <label>{t.name}<input name="title" required maxlength="120" value={copySource?.plan.title ?? ''} /></label>
        <label>{t.goal}<textarea name="goal" required maxlength="2000" rows="2" value={copySource?.plan.goal ?? ''}></textarea></label>
        <div class="plan-fields">
          <label>{t.start}<input name="start" type="date" min={today} required value={today} /></label>
          <label>{t.end}<input name="end" type="date" min={today} required value={model.shift(today, copySource
            ? Math.round((Date.parse(copySource.plan.end) - Date.parse(copySource.plan.start)) / 86400000) : 13)} /></label>
        </div>
        <button class="studio-primary" disabled={busy}>{t.save}</button>
      </form>
    {:else if selected && proposal && draft}
      <PlanEditor {model} {lang} {snapshot} {proposal} {today} update={value => putDraft(selected, value)}
        saveTemplate={template => save(next => { next.templates.push(template); })}
        review={replaceId => {
          const source = snapshot?.plans.find(row => row.id === proposal.source?.id);
          const releaseSuspensionId = source?.competition && proposal.source?.mode === 'revise' ? campHold(source)?.id : undefined;
          inspect({ kind: 'publish', draftId: selected, replaceId, releaseSuspensionId });
        }}
        discard={async () => { if (await save(next => { next.drafts = next.drafts.filter(row => row.id !== selected); })) select(''); }} />
    {:else if current}
      <article class="studio-card plan-stack">
        <div class="plan-row"><h3>{current.title}</h3><strong>{status(current)}</strong></div>
        <p>{date(current.start)} – {date(current.end)}</p>
        {#if current.goal}<p>{current.goal}</p>{/if}
        {#if current.competition}
          <p><strong>{camp.camp}</strong> · {current.competition.discipline}</p>
          <p>{postponed ? camp.pastDate : camp.date} · {date(current.competition.date)} · {camp[current.competition.dateStatus]}</p>
        {/if}
        {#if phase}<p>{t.currentPhase} · {phase.name}</p>{/if}
        {#if current.queued?.replaces && !postponed}<p>{t.reservation} · {snapshot.plans.find(row => row.id === current?.queued?.replaces)?.title}</p>{/if}
        {#if hold && current.status !== 'archived'}<p>{t.hold} · {date(hold.start)}{hold.end ? ' – ' + date(hold.end) : ''}</p>{/if}
        {#if current.handbook}
          <details><summary>{t.handbook}</summary>
            <dl>{#each Object.entries(current.handbook) as [key, value]}
              {#if value.length}<dt>{t[key as keyof typeof current.handbook]}</dt><dd>{Array.isArray(value) ? value.join(', ') : value}</dd>{/if}
            {/each}</dl>
          </details>
        {/if}
        {#if current.phases?.length}
          <details><summary>{t.phases}</summary><ul>{#each current.phases as row}<li>{row.name} · {date(row.start)} – {date(row.end)}</li>{/each}</ul></details>
        {/if}
        <div class="plan-actions">
          {#if current.status !== 'archived' && (current.end >= today || postponed)}
            <button type="button" onclick={() => edit(current!)}>{postponed && current.competition ? camp.revise : current.competition ? camp.editDate : t.edit}</button>
          {/if}
          {#if current.competition && current.status !== 'archived'}
            {#if !postponed && current.competition.dateStatus === 'estimated' && current.competition.date >= today}
              <button type="button" onclick={() => inspect({kind: 'confirmDate', planId: current!.id})}>{camp.confirmDate}</button>
            {/if}
            {#if !postponed && today <= current.end}
              <button type="button" onclick={() => inspect({kind: 'pause', planId: current!.id, start: today, end: null, reason: 'camp-hold'})}>{camp.postpone}</button>
            {/if}
            <button type="button" onclick={() => inspect({kind: 'end', planId: current!.id, reason: 'cancelled'})}>{camp.cancelCamp}</button>
          {/if}
          {#if current.status === 'active'}
            {#if today <= current.end && !onHold}<button type="button" onclick={() => { pauseOpen = !pauseOpen; }}>{t.pause}</button>{/if}
            {#if today >= current.end && hold?.end !== null}
              <button type="button" onclick={() => inspect({ kind: 'end', planId: current!.id, reason: 'completed' })}>{t.finish}</button>
            {/if}
            {#if !current.competition}<button type="button" onclick={() => inspect({ kind: 'end', planId: current!.id, reason: 'stopped' })}>{t.archive}</button>{/if}
            <a href={'#ai:remaining:' + current.id}>{postponed && current.competition ? camp.reviseAI : workspaceCopy[lang].remaining}</a>
          {:else if current.status === 'upcoming'}
            {#if postponed && current.competition}
              <a href={'#ai:remaining:' + current.id}>{camp.reviseAI}</a>
            {:else if current.start <= today && current.end >= today}
              <button type="button" onclick={() => inspect({ kind: 'start', planId: current!.id })}>{t.activateQueued}</button>
            {/if}
            {#if !current.competition}<button type="button" onclick={() => inspect({ kind: 'end', planId: current!.id, reason: 'cancelled' })}>{t.withdraw}</button>{/if}
          {:else}
            {#if current.competition && current.ended?.reason === 'cancelled'}
              <button type="button" onclick={() => {copySource = undefined; creating = true;}}>{camp.newPlan}</button>
              <a href="#ai">{t.ai}</a>
            {/if}
            <button type="button" onclick={() => { copySource = { plan: current!, mode: 'repeat' }; creating = true; }}>{t.repeat}</button>
            <button type="button" onclick={() => { copySource = { plan: current!, mode: 'continue' }; creating = true; }}>{t.continue}</button>
            <a href={'#ai:continue:' + current.id}>{workspaceCopy[lang].continue}</a>
            <a href="#today">{t.independent}</a>
          {/if}
        </div>
        {#if current.status === 'upcoming' && current.start <= today && !postponed}<p>{t.due}</p>{/if}
        {#if pauseOpen && current.status === 'active'}
          <form class="plan-stack" onsubmit={pause}>
            <p>{t.pauseExplanation}</p>
            <div class="plan-fields">
              <label>{t.start}<input name="start" type="date" min={today} max={current.end} value={today} required /></label>
              {#if !openEnded}<label>{t.end}<input name="end" type="date" min={today} max={current.end} value={today} required /></label>{/if}
            </div>
            <label class="plan-check"><input type="checkbox" bind:checked={openEnded} /> {t.ongoing}</label>
            <button>{t.pause}</button>
          </form>
        {/if}
        {#if hold?.reason === 'pause' && current.status === 'active'}
          <div class="plan-stack">
            <p>{t.resume}</p>
            <div class="plan-actions">
              <button type="button" onclick={() => inspect({ kind: 'resume', planId: current!.id, suspensionId: hold.id })}>{t.resumeCalendar}</button>
              <button type="button" disabled={hold.start >= today} onclick={() => inspect({ kind: 'resume', planId: current!.id, suspensionId: hold.id, shift: true })}>{t.shift}</button>
              <a href={'#ai:remaining:' + current.id}>{t.ai}</a>
            </div>
          </div>
        {/if}
      </article>

      <article class="studio-card plan-stack">
        <h3>{t.weeks}</h3>
        <div class="plan-actions">
          <button type="button" aria-label={t.previous} disabled={thisWeek <= model.monday(current.start)}
            onclick={() => { detailWeek = model.shift(thisWeek, -7); }}>←</button>
          <label>{t.date}<input type="date" min={current.start} max={current.end} value={thisWeek < current.start ? current.start : thisWeek}
            onchange={event => { if (model.isDate(event.currentTarget.value)) detailWeek = model.monday(event.currentTarget.value); }} /></label>
          <button type="button" aria-label={t.next} disabled={model.shift(thisWeek, 6) >= current.end}
            onclick={() => { detailWeek = model.shift(thisWeek, 7); }}>→</button>
          <a href={'#week:' + thisWeek}>{t.calendar}</a>
        </div>
        {#each current.weeks?.filter(row => row.start <= model.shift(thisWeek, 6) && row.end >= thisWeek) ?? [] as week}
          {#if week.focus}<p><strong>{week.focus}</strong></p>{/if}
          {#if week.priorities.length}<ul>{#each week.priorities as item}<li>{item}</li>{/each}</ul>{/if}
        {/each}
        {#each current.weeklyTargets?.filter(row => row.weekStart === thisWeek) ?? [] as row}
          <p>{camp.weeklyTargets} · {row.activity} × {row.count} · {t[row.priority]}</p>
        {/each}
        {#each weekRows as row (row.id)}
          {@const availability = obligationState(model, snapshot, row)}
          <div class="plan-row plan-list-row">
            <p>{formatBooking(row)}{availability === 'suspended' ? ' · ' + t.paused : availability === 'withdrawn' ? ' · ' + t.stopped : ''}</p>
            {#if availability === 'eligible' || snapshot.logs.some(log => log.sessionId === row.id)}
              <a href={occurrenceHash(row.id)}>{t.historyLog}</a>
            {/if}
          </div>
        {:else}<p>{t.noWorkouts}</p>{/each}
      </article>

      {#if report}
        <article class="studio-card plan-stack">
          <h3>{t.report}</h3>
          {#if report.provisional}<p>{t.reportPending}</p>{/if}
          <dl class="plan-stats">
            <div><dt>{t.planned}</dt><dd>{report.planned}</dd></div>
            <div><dt>{t.done}</dt><dd>{report.completed}</dd></div>
            <div><dt>{t.partial}</dt><dd>{report.partial}</dd></div>
            <div><dt>{t.misses}</dt><dd>{report.missed}</dd></div>
            <div><dt>{t.duration}</dt><dd>{report.plannedMinutes}</dd></div>
            <div><dt>{t.actualMinutes}</dt><dd>{report.minutes}</dd></div>
          </dl>
          {#if report.categories.size}
            <ul>{#each [...report.categories] as [category, count]}<li>{trainingCopy[lang].category[category as Category] ?? category} · {count}</li>{/each}</ul>
          {/if}
          {#if current.status === 'archived'}
            <details><summary>{t.nextSummary}</summary>
              <label class="plan-check"><input type="checkbox" bind:checked={selectedGoal} /> {t.includeGoal}</label>
              <label class="plan-check"><input type="checkbox" bind:checked={selectedResults} /> {t.includeResults}</label>
              <button type="button" disabled={!selectedGoal && !selectedResults} onclick={copySummary}>{t.copySummary}</button>
            </details>
          {/if}
        </article>
      {/if}
      {#if current.status === 'archived' && current.competition}
        {#key current.id}
          <form class="studio-card plan-stack" onsubmit={saveReflection}>
            <h3>{camp.reflection}</h3>
            <label>{camp.result}<input name="result" maxlength="1000" value={current.reflection?.result ?? ''} /></label>
            <label>{camp.lesson}<textarea name="lesson" rows="2" maxlength="1000" value={current.reflection?.lesson ?? ''}></textarea></label>
            <label>{camp.notes}<textarea name="notes" rows="2" maxlength="1000" value={current.reflection?.notes ?? ''}></textarea></label>
            <button disabled={busy || !online}>{camp.saveReflection}</button>
          </form>
        {/key}
      {/if}
      {#if current.versions?.length}
        <article class="studio-card">
          <h3>{t.history}</h3>
          {#each [...current.versions].reverse() as version (version.id)}
            <details><summary>{t.revision} · {date(version.effective)}</summary>
              <p>{version.content.title} · {date(version.content.start)} – {date(version.content.end)}</p>
              {#if version.content.competition}<p>{camp.date} · {date(version.content.competition.date)} · {camp[version.content.competition.dateStatus]}</p>{/if}
              {#if version.content.goal}<p>{version.content.goal}</p>{/if}
              {#each version.content.phases ?? [] as row}<p>{row.name} · {date(row.start)} – {date(row.end)}</p>{/each}
              {#if version.content.handbook}
                <dl>{#each Object.entries(version.content.handbook) as [key, value]}
                  {#if value.length}<dt>{t[key as keyof typeof version.content.handbook]}</dt><dd>{Array.isArray(value) ? value.join(', ') : value}</dd>{/if}
                {/each}</dl>
              {/if}
              {#if version.workouts?.length}<ul>
                {#each version.workouts as row (row.id)}
                  <li>{row.planned.title} · {date(row.planned.placement.date)} · {t[row.priority]}
                    {#if row.planned.notes}<p>{row.planned.notes}</p>{/if}
                    {#each row.planned.steps ?? [] as step (step.id)}<p>{step.title}{step.instructions ? ' · ' + step.instructions : ''}</p>{/each}
                  </li>
                {/each}
              </ul>{/if}
            </details>
          {/each}
        </article>
      {/if}
    {:else}
      <div class="plan-actions">
        <button class="studio-primary" type="button" onclick={() => { creating = true; }}>{t.create}</button>
        <a href="#ai">{t.ai}</a>
      </div>
      {#if drafts.length}
        <article class="studio-card plan-stack">
          <h3>{t.draft}</h3>
          {#each drafts as row (row.id)}
            {@const item = manualProposal(row)!}
            <div class="plan-row plan-list-row">
              <p><strong>{row.title}</strong><br />{date(item.start)} – {date(item.end)}</p>
              <button type="button" onclick={() => select(row.id)}>{t.openDraft}</button>
            </div>
          {/each}
        </article>
      {/if}
      {#each groups as group}
        {@const plans = snapshot.plans.filter(row => row.status === group).sort((a, b) =>
          group === 'archived' ? b.start.localeCompare(a.start) : a.start.localeCompare(b.start))}
        {#if plans.length}
          <article class="studio-card plan-stack">
            <h3>{t[group]}</h3>
            {#each plans as plan (plan.id)}
              <div class="plan-row plan-list-row">
                <p><strong>{plan.title}</strong><br />{date(plan.start)} – {date(plan.end)} · {status(plan)}</p>
                <button type="button" onclick={() => select(plan.id)}>{plan.title}</button>
              </div>
            {/each}
          </article>
        {/if}
      {/each}
      {#if !snapshot.plans.length && !drafts.length}<p>{t.empty}</p>{/if}
      <a href="#periods">{t.legacy}</a>
    {/if}
  {/if}
</div>
