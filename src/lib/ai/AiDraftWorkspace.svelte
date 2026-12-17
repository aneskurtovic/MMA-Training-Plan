
<script lang="ts">
  import {onMount, tick} from 'svelte';
  import type {Locale} from '../shell';
  import {localDate, occurrenceHash, type Occurrence, type Planner} from '../training/planner';
  import {adaptationCommands, previewTransition, type Transition} from '../plans/lifecycle';
  import CalendarChanges from '../plans/CalendarChanges.svelte';
  import {campCopy} from '../plans/camp-copy';
  import {planCopy} from '../plans/copy';
  import type {DraftWorkout} from '../plans/types';
  import {firstWorkout, type PlanningSnapshot} from './activation';
  import {findingMessage} from './reader/copy';
  import {decode, InvalidDraft, fail} from './reader';
  import type {Finding} from './contract';
  import AiRequestForm from './AiRequestForm.svelte';
  import AiDraftReview from './AiDraftReview.svelte';
  import {workspaceCopy} from './workspace-copy';
  import {assembleParts, exchangeHeader, readExchange, stagePart} from './workspace-exchange';
  import {workspacePrompt, type WorkspaceSnapshot} from './workspace-request';
  import {readSuggestion, reviewWorkspace} from './workspace-review';
  import {requiresHandoff, workspaceDraft, workspaceRequest,
    type AiDraft, type BookingEdit, type Intent, type Suggestion, type WorkspaceRequest} from './workspace-types';

  type Connection = ReturnType<typeof import('../../../planner/account-sync.js').accountSync>;
  let {model, lang, connection, initial}: {model: Planner; lang: Locale; connection: Connection;
    initial?: {intent: Intent; id?: string}} = $props();
  let snapshot = $state.raw<WorkspaceSnapshot>();
  let selected = $state<string>();
  let reply = $state('');
  let editedJson = $state('');
  let editingJson = $state(false);
  let renameValue = $state('');
  let renaming = $state(false);
  let busy = $state(false);
  let online = $state(true);
  let error = $state<Finding>();
  let notice = $state<keyof typeof workspaceCopy.en>();
  let conflict = $state.raw<ReturnType<typeof readExchange>>();
  let oldPart = $state('');
  let replaceId = $state('');
  let application = $state<string>();
  let promptText = $state<HTMLTextAreaElement>();
  let pasteText = $state<HTMLTextAreaElement>();
  let reviewHeading = $state<HTMLElement>();
  let calendarHeading = $state<HTMLHeadingElement>();

  const t = $derived(workspaceCopy[lang]);
  const camp = $derived(campCopy[lang]);
  const plans = $derived(planCopy[lang]);
  const requests = $derived(snapshot?.requests.filter(workspaceRequest) ?? []);
  const drafts = $derived(snapshot?.drafts.filter(workspaceDraft).toReversed() ?? []);
  const draft = $derived(drafts.find(row => row.id === selected));
  const request = $derived(requests.find(row => row.id === draft?.requestId));
  const stage = $derived(draft?.proposal.multipart);
  const missingParts = $derived(stage ? Array.from({length: stage.total}, (_, index) => index + 1).filter(index => !stage.parts[index]) : []);
  const applied = $derived(draft?.proposal.appliedPlanId !== undefined || snapshot?.plans.some(row => row.id === draft?.id));
  const published = $derived(snapshot?.plans.find(row => row.id === (draft?.proposal.appliedPlanId ?? draft?.id)));
  const first = $derived(published && snapshot ? firstWorkout(snapshot as unknown as PlanningSnapshot, published.id) : undefined);
  const approved = $derived(draft?.proposal.approved);
  const handedOff = $derived(approved && requiresHandoff(approved));
  const review = $derived(!applied && snapshot && draft?.proposal.document
    ? reviewWorkspace(model, snapshot, draft, request, draft.proposal.language) : undefined);
  const ready = $derived(review?.selection);
  const handoff = $derived(ready && requiresHandoff(ready));
  const text = $derived(request ? workspacePrompt(request) : '');
  const mapClasses = $derived(snapshot && review?.full ? model.readOccurrences(snapshot, review.full.program ?? review.full.scope)
    .filter((row: Occurrence) => (row.commitmentId || row.legacy && row.planned.activity === 'club') && row.status === 'planned'
      && row.planned.placement.date >= (review?.full?.program ?? review?.full?.scope)!.start
      && row.planned.placement.date <= (review?.full?.program ?? review?.full?.scope)!.end) as Occurrence[] : []);
  const incumbent = $derived(ready?.program && snapshot ? snapshot.plans.find(plan => plan.status === 'active'
    && plan.start <= ready!.program!.end && ready!.program!.start <= plan.end) : undefined);
  const transition = $derived(draft ? {kind: 'publish' as const, draftId: draft.id, ...(incumbent?.id && replaceId === incumbent.id ? {replaceId} : {})} : undefined);
  const preview = $derived.by(() => {
    if (!snapshot || !draft || !ready || handoff || !transition || published) return;
    try {
      const next = putDraft(snapshot, {...draft, proposal: {...draft.proposal, approved: ready}});
      return previewTransition(model, next, transition, localDate(ready.scope.timezone), model.uid);
    } catch {
      return;
    }
  });
  const applications = $derived(snapshot && draft && approved && handedOff && !applied
    ? adaptationCommands(snapshot, draft.id, approved).filter(row => row.kind === 'publish') : []);
  const applicationCommand = $derived(applications.find(row => row.application === application));
  const applicationPreview = $derived.by(() => {
    if (!snapshot || !applicationCommand || !approved) return;
    const changed = review?.findings.find(row => row.severity === 'error');
    if (changed) return {error: finding(changed)};
    try {
      const date = localDate(approved.scope.timezone);
      return {result: previewTransition(model, snapshot, applicationCommand, date, model.uid), revision: snapshot.revision, date};
    } catch (error) {
      return {error: plans.errors[(error as Error).message as keyof typeof plans.errors] ?? t.invalid};
    }
  });

  async function load() {
    return await model.load() as unknown as WorkspaceSnapshot;
  }
  function accept(next: WorkspaceSnapshot) {
    if (!snapshot || next.revision >= snapshot.revision) snapshot = next;
  }
  async function refresh() {
    try {
      accept(await load());
      if (selected === undefined) selected = initial ? '' : drafts[0]?.id ?? '';
    } catch {
      notice = 'failed';
    }
  }
  onMount(() => {
    let connectionChange = 0;
    const onlineStatus = async () => {
      const change = ++connectionChange;
      online = false;
      if (!navigator.onLine) return;
      await connection.sync();
      await refresh();
      if (change === connectionChange) online = navigator.onLine;
    };
    const stateEvents = ['sylar:local-change', 'sylar:cloud-change'];
    for (const event of stateEvents) addEventListener(event, refresh);
    for (const event of ['online', 'offline']) addEventListener(event, onlineStatus);
    void onlineStatus();
    void refresh();
    return () => {
      for (const event of stateEvents) removeEventListener(event, refresh);
      for (const event of ['online', 'offline']) removeEventListener(event, onlineStatus);
    };
  });

  function choose(id: string) {
    selected = id;
    reply = '';
    renaming = false;
    editingJson = false;
    error = undefined;
    notice = undefined;
    conflict = undefined;
    replaceId = '';
    application = undefined;
  }
  function blank(title: string, scope?: WorkspaceRequest): AiDraft {
    return {id: model.uid(), requestId: scope?.id ?? null, title,
      proposal: {kind: 'ai-workspace', language: scope?.language ?? lang, excluded: [], edits: {},
        mappings: {places: {}, classes: {}}, profileDecisions: {}}};
  }
  function putDraft(state: WorkspaceSnapshot, row: AiDraft) {
    return {...state, drafts: state.drafts.some(item => item.id === row.id)
      ? state.drafts.map(item => item.id === row.id ? row : item) : [...state.drafts, row]};
  }
  async function saveState(current: WorkspaceSnapshot, next: WorkspaceSnapshot) {
    const stored = await model.commit(next, current.revision) as unknown as WorkspaceSnapshot;
    accept(stored);
    dispatchEvent(new Event('sylar:local-change'));
    return stored;
  }
  async function execute(run: (current: WorkspaceSnapshot) => Promise<void>, reviewed = true) {
    if (busy) return;
    busy = true;
    error = undefined;
    notice = undefined;
    try {
      const current = await load();
      if (reviewed && snapshot?.revision !== current.revision) throw new Error('stale');
      accept(current);
      await run(current);
    } catch (problem) {
      if (problem instanceof InvalidDraft) error = problem.finding;
      else notice = problem instanceof Error && problem.message === 'stale' ? 'stale' : 'failed';
      await refresh();
    } finally {
      busy = false;
    }
  }

  async function prepare(scope: WorkspaceRequest) {
    await execute(async current => {
      const row = blank(t[scope.scope.intent], scope);
      await saveState(current, putDraft({...current, requests: [...current.requests, scope]}, row));
      choose(row.id);
      await tick();
      promptText?.focus();
    });
  }

  function withDocument(state: WorkspaceSnapshot, row: AiDraft, document: ReturnType<typeof exchangeHeader> | Record<string, unknown>,
    scope: WorkspaceRequest | undefined, retainEdits = false): AiDraft {
    const current = row.proposal;
    const proposal = {...current, document, approved: undefined,
      ...(!retainEdits ? {excluded: [], edits: {}, mappings: {places: {}, classes: {}}} : {})};
    const next = {...row, proposal};
    const checked = reviewWorkspace(model, state, next, scope, proposal.language);
    if (!proposal.origin && checked.full) {
      proposal.origin = document;
      if (checked.full.program) next.title = checked.full.program.title;
    }
    return next;
  }

  async function importReply(replace = false) {
    await execute(async current => {
      const savedRequests = current.requests.filter(workspaceRequest);
      const input = replace && conflict ? conflict : readExchange(reply, savedRequests);
      const scope = input.request;
      let row = draft && !published && !handedOff && draft.requestId === (scope?.id ?? null) ? draft : undefined;
      if (input.part && row?.proposal.multipart?.group !== input.part.group) {
        const match = current.drafts.filter(workspaceDraft).find(item => item.requestId === (scope?.id ?? null)
          && item.proposal.multipart?.group === input.part?.group && !item.proposal.approved);
        row = match ?? row;
      } else if (!row && scope) {
        row = current.drafts.filter(workspaceDraft).find(item => item.requestId === scope.id && !item.proposal.document
          && !item.proposal.approved);
      }
      row ??= blank(scope ? t[scope.scope.intent] : t.standalone, scope);
      if (input.part) {
        const result = stagePart(input, row.proposal.multipart, replace);
        if (result.conflict) {
          conflict = input;
          oldPart = JSON.stringify(result.conflict, null, 2);
          return;
        }
        if (!result.stage) return;
        const staged = {...row, proposal: {...row.proposal, multipart: result.stage,
          ...(result.duplicate ? {} : {document: undefined, approved: undefined})}};
        let complete;
        let assemblyError;
        try {
          complete = assembleParts(result.stage);
        } catch (problem) {
          if (!(problem instanceof InvalidDraft)) throw problem;
          assemblyError = problem.finding;
        }
        if (!result.duplicate || !row.proposal.document && complete) {
          await saveState(current, putDraft(current, complete ? withDocument(current, staged, complete, scope) : staged));
        }
        choose(row.id);
        error = assemblyError;
      } else {
        const base = {...row, proposal: {...row.proposal, multipart: undefined}};
        await saveState(current, putDraft(current, withDocument(current, base, input.document, scope)));
        choose(row.id);
      }
      await tick();
      (reviewHeading ?? pasteText)?.focus();
    }, false);
  }

  async function mutate(update: (row: AiDraft, current: WorkspaceSnapshot) => AiDraft | null) {
    const id = draft?.id;
    await execute(async current => {
      const row = current.drafts.find(item => item.id === id);
      if (!row || !workspaceDraft(row)) throw new Error('stale');
      const next = update(row, current);
      await saveState(current, next ? putDraft(current, next) : {...current, drafts: current.drafts.filter(item => item.id !== id)});
    });
  }
  function change(patch: Partial<AiDraft['proposal']>) {
    return mutate(row => ({...row, proposal: {...row.proposal, ...patch, approved: undefined}}));
  }
  function include(id: string, value: boolean) {
    return mutate(row => ({...row, proposal: {...row.proposal, approved: undefined,
      excluded: value ? row.proposal.excluded.filter(item => item !== id) : [...new Set([...row.proposal.excluded, id])]}}));
  }
  function map(kind: 'places' | 'classes', label: string, value: string | null) {
    if (draft) void change({mappings: {...draft.proposal.mappings, [kind]: {...draft.proposal.mappings[kind], [label]: value}}});
  }
  function edit(id: string, patch: BookingEdit) {
    return mutate((row, current) => {
      const next = {...row, proposal: {...row.proposal, approved: undefined, edits: {...row.proposal.edits, [id]: patch}}};
      const checked = reviewWorkspace(model, current, next, request, next.proposal.language);
      const problem = checked.findings.find(row => row.severity === 'error');
      if (!checked.full && problem) throw new InvalidDraft(problem);
      return next;
    });
  }
  async function saveWorkout(workout: DraftWorkout) {
    await execute(async current => {
      if (current.templates.some(row => row.id === workout.id)) return;
      await saveState(current, {...current, templates: [...current.templates, {id: workout.id, prescription: workout.planned}]});
    });
  }
  async function profileSuggestion(id: string, entry: Suggestion | 'decline' | 'undo') {
    if (entry === 'decline' || entry === 'undo') {
      await include('suggestion:' + id.split(':', 1)[0], entry === 'undo');
      return;
    }
    await execute(async current => {
      if (!draft || !current.profile || Object.hasOwn(draft.proposal.profileDecisions, id)) return;
      const suggestion = readSuggestion(entry, 'suggestions');
      const profile = {...current.profile, questionnaire: {...current.profile.questionnaire}};
      if (suggestion.scope === 'temporary') {
        if (suggestion.end < localDate(profile.timezone)) fail('pastPlan', 'suggestions');
        const records = profile.temporaryTraining ?? [];
        if (!records.some(row => row.value === suggestion.value && row.start === suggestion.start && row.end === suggestion.end)) {
          const {value, start, end} = suggestion;
          profile.temporaryTraining = [...records, {id: model.uid(), value, start, end}];
        }
      } else if (suggestion.field === 'equipment.add') {
        const previous = profile.questionnaire.equipment?.split(/[,\n]/).map(item => item.trim()).filter(Boolean) ?? [];
        if (!previous.some(item => item.toLowerCase() === suggestion.value.toLowerCase())) previous.push(suggestion.value);
        profile.questionnaire.equipment = previous.join(', ');
      } else {
        const names = {monday: 'ponedjeljak', tuesday: 'utorak', wednesday: 'srijeda', thursday: 'četvrtak',
          friday: 'petak', saturday: 'subota', sunday: 'nedjelja'};
        profile.questionnaire.restPreferences = lang === 'bs' ? names[suggestion.value as keyof typeof names] : suggestion.value;
      }
      const next = {...draft, proposal: {...draft.proposal, approved: undefined,
        profileDecisions: {...draft.proposal.profileDecisions, [id]: suggestion}}};
      await saveState(current, putDraft({...current, profile}, next));
    });
  }
  async function duplicate() {
    if (!draft) return;
    const source = draft;
    await execute(async current => {
      const id = model.uid();
      const prefix = (key: string) => key.startsWith(source.id + ':') ? id + key.slice(source.id.length) : key;
      const next = {...source, id, title: (source.title + ' · ' + t.duplicate).slice(0, 120),
        proposal: {...source.proposal, approved: undefined, appliedPlanId: undefined,
          excluded: source.proposal.excluded.map(prefix),
          edits: Object.fromEntries(Object.entries(source.proposal.edits).map(([key, value]) => [prefix(key), value]))}};
      await saveState(current, putDraft(current, next));
      choose(next.id);
    });
  }
  async function saveJson(event: SubmitEvent) {
    event.preventDefault();
    await mutate((row, current) => {
      const doc = exchangeHeader(decode(editedJson));
      if (doc.request !== request?.id || doc.part !== undefined) fail('unknownRequest', 'request');
      const next = withDocument(current, row, doc, request, true);
      editingJson = false;
      return next;
    });
  }

  async function approve() {
    if (!ready || !draft || !transition || (!handoff && (!preview || !online))) return;
    const proposals = ready;
    const command: Transition = transition;
    const keys = preview?.findings.map(row => row.key);
    await execute(async current => {
      const next = {...draft!, proposal: {...draft!.proposal, approved: proposals}};
      const saved = await saveState(current, putDraft(current, next));
      if (requiresHandoff(proposals)) return;
      const result = await connection.transition(command, saved.revision, keys);
      await refresh();
      if (result.code) notice = ['stale', 'online', 'pending'].includes(result.code)
        ? result.code as 'stale' | 'online' | 'pending' : 'invalid';
    });
  }

  async function applyApproved() {
    const reviewed = applicationPreview;
    const command = applicationCommand;
    if (!command || !reviewed?.result || !online) return;
    await execute(async () => {
      const result = await connection.transition(command, reviewed.revision, reviewed.result.findings.map(row => row.key), reviewed.date);
      await refresh();
      if (result.code) {
        application = undefined;
        notice = ['stale', 'online', 'pending'].includes(result.code) ? result.code as 'stale' | 'online' | 'pending' : 'invalid';
      }
    });
  }

  async function chooseApplication(value: typeof application) {
    application = value;
    notice = undefined;
    await tick();
    calendarHeading?.focus({preventScroll: true});
    calendarHeading?.scrollIntoView({block: 'start'});
  }

  async function copy(value: string) {
    try {
      await navigator.clipboard.writeText(value);
      notice = 'copied';
    } catch {
      notice = 'clipboard';
    }
  }

  function finding(row: Finding) {
    const codes = {
      unknownRequest: t.unknownRequest, scope: t.scope, changedScope: t.changedScope, competition: t.competitionError,
      placement: t.placement, suggestion: t.suggestionError, partMismatch: t.partMismatch, partConflict: t.partConflictField,
      restConflict: t.restConflict, equipmentPending: t.equipmentPending, timeChange: t.timeChange,
      profileZone: t.profileZone, pastPlan: t.pastPlan, unmapped: t.unmapped,
    };
    const label = codes[row.code as keyof typeof codes];
    return label ? [label, ...(row.values ?? [])].join(' · ') : findingMessage(row, lang);
  }
  const findings = $derived([...(error ? [error] : []), ...(review?.findings ?? [])]);
  const firstError = $derived(findings.find(row => row.severity === 'error'));
  const correction = $derived([t.correctionLead + ' · ' + (firstError ? firstError.path + ' · ' + finding(firstError) : ''),
    request ? 'request: ' + request.id : '', t.correctionParts].filter(Boolean).join('\n\n'));
</script>

<div class="draft-workspace">
  {#if snapshot}
    <section class="draft-card">
      <div class="draft-actions draft-library">
        <label>{t.saved}
          <select aria-label={t.saved} value={selected ?? ''} disabled={busy} onchange={(event) => choose(event.currentTarget.value)}>
            <option value="">{t.newDraft}</option>
            {#each drafts as row (row.id)}
              <option value={row.id}>{row.title} · {row.proposal.appliedPlanId !== undefined || snapshot.plans.some(item => item.id === row.id) ? camp.applied
                : row.proposal.approved && requiresHandoff(row.proposal.approved) ? t.handoffSaved
                  : row.proposal.document || row.proposal.multipart ? t.statusDraft : t.statusRequest}</option>
            {/each}
          </select>
        </label>
        {#if draft}
          <button type="button" disabled={busy} onclick={() => {renaming = !renaming; renameValue = draft?.title ?? '';}}>{t.rename}</button>
          <button type="button" disabled={busy} onclick={duplicate}>{t.duplicate}</button>
          {#if !applied}
            <button type="button" disabled={busy} onclick={async () => {
              if (confirm(t.deletePrompt)) { await mutate(() => null); if (!drafts.some(row => row.id === selected)) choose(''); }
            }}>{t.delete}</button>
          {/if}
        {/if}
      </div>
      {#if renaming && draft}
        <form class="draft-form" onsubmit={async (event) => {
          event.preventDefault();
          if (renameValue.trim()) {await mutate(row => ({...row, title: renameValue.trim()})); renaming = false;}
        }}>
          <label>{t.draftName}<input bind:value={renameValue} required maxlength="120" /></label>
          <div class="draft-actions"><button disabled={busy}>{t.save}</button><button type="button" onclick={() => renaming = false}>{t.cancel}</button></div>
        </form>
      {/if}
    </section>

    {#if !draft}
      <section class="draft-card"><AiRequestForm {model} {snapshot} {lang} {initial} {busy} onPrepare={prepare} /></section>
    {:else if applied}
      <section class="draft-card">
        <h2>{handedOff ? camp.applied : t.published}</h2>
        {#if published}<p>{published.title} · {published.start} – {published.end}</p>{/if}
        <div class="draft-actions">
          {#if first && !handedOff}<a class="studio-primary" href={occurrenceHash(first.id)}>{t.firstWorkout}</a>{/if}
          {#if published}<a class="button" href={'#plan:' + published.id}>{plans.heading}</a>{/if}
          <a class="button" href="#week">{t.weekView}</a>
        </div>
      </section>
    {:else if handedOff}
      <section class="draft-card">
        <h2>{t.handoffSaved}</h2>
        <div class="draft-actions">
          {#each applications as command (command.application)}
            <button type="button" disabled={busy} aria-pressed={application === command.application}
              onclick={() => chooseApplication(command.application)}>{command.releaseSuspensionId ? camp.revise
                : command.application === 'revise' ? plans.keepIdentity : command.application === 'replacement' ? plans.newIdentity : camp.review}</button>
          {/each}
          <button type="button" disabled={busy} onclick={() => {application = undefined; void change({});}}>{t.reopen}</button>
        </div>
        {#if applicationPreview?.error}<p role="status">{applicationPreview.error}</p>{/if}
        {#if applicationPreview?.result}
          {@const result = applicationPreview.result}
          {@const target = result.target}
          {@const prior = snapshot.plans.find(row => row.id === (applicationCommand?.replaceId ?? target?.id))}
          <h3 tabindex="-1" bind:this={calendarHeading}>{camp.review}</h3>
          {#if prior && applicationCommand?.replaceId}<p>{plans.cutover} · {prior.title} → {target?.title}</p>{/if}
          {#if target}
            <p>{target.title} · {target.start} – {target.end}</p>
            {#if prior && prior.id === target.id && prior.end !== target.end}<p>{plans.end} · {prior.end} → {target.end}</p>{/if}
            {#if target.competition}
              <p>{camp.date} · {target.competition.date} · {camp[target.competition.dateStatus]}</p>
              {#if prior?.competition && prior.competition.date !== target.competition.date}
                <p>{camp.pastDate} · {prior.competition.date}</p>
              {/if}
            {/if}
            {#if target.phases?.length && JSON.stringify(target.phases) !== JSON.stringify(prior?.phases)}
              {#if prior?.phases?.length}
                <details><summary>{camp.previousPhases}</summary><ul>{#each prior.phases as phase}<li>{phase.name} · {phase.start} – {phase.end}</li>{/each}</ul></details>
              {/if}
              <p>{camp.revisedPhase}</p><ul>{#each target.phases as phase}<li>{phase.name} · {phase.start} – {phase.end}</li>{/each}</ul>
            {/if}
            {#if target.restDates?.length && JSON.stringify(target.restDates) !== JSON.stringify(prior?.restDates)}
              <p>{camp.restDates} · {target.restDates.join(', ')}</p>
            {/if}
            {#if target.weeklyTargets?.length && JSON.stringify(target.weeklyTargets) !== JSON.stringify(prior?.weeklyTargets)}
              <p>{camp.weeklyTargets}</p><ul>{#each target.weeklyTargets as row}<li>{row.weekStart} · {row.activity} × {row.count} · {plans[row.priority]}</li>{/each}</ul>
            {/if}
          {/if}
          <CalendarChanges changes={result.changes} findings={result.findings} {lang} />
          {#if applicationCommand?.releaseSuspensionId}<p>{camp.releaseHelp}</p>{/if}
          <p>{camp.independent}</p>
          {#if !online}<p>{t.online}</p>{/if}
          <div class="draft-actions"><button class="studio-primary" type="button" disabled={busy || !online} onclick={applyApproved}>
            {applicationCommand?.releaseSuspensionId ? camp.release : camp.apply}</button></div>
        {/if}
      </section>
    {:else if request}
      <details class="draft-card" open={!draft.proposal.document && !stage}>
        <summary>{t.prompt} · {t[request.scope.intent]}</summary>
        <p>{t.privacy}</p>
        <textarea aria-label={t.prompt} bind:this={promptText} readonly value={text} rows="9"></textarea>
        <div class="draft-actions">
          <button type="button" onclick={() => copy(text)}>{t.copy}</button>
          <button type="button" onclick={() => pasteText?.focus()}>{t.paste} ↓</button>
        </div>
      </details>
    {/if}

    {#if !applied && !handedOff}
      <section class="draft-card">
        <h2>{t.paste}</h2>
        <form class="draft-form" onsubmit={(event) => {event.preventDefault(); void importReply();}}>
          <label>{t.json}<textarea bind:this={pasteText} bind:value={reply} rows="6" spellcheck="false" maxlength="256000"></textarea></label>
          <div class="draft-actions"><button class="studio-primary" disabled={!reply.trim() || busy}>{t.review}</button></div>
        </form>
        {#if stage}
          <p role="status">{t.received} · {Object.keys(stage.parts).join(', ')} / {stage.total}</p>
          <p>{t.missing} · {missingParts.join(', ') || t.none}</p>
          <div class="draft-actions">
            <button type="button" disabled={busy} onclick={() => {if (confirm(t.discardPrompt)) void change({multipart: undefined});}}>{t.discardParts}</button>
          </div>
        {/if}
        {#if conflict}
          <p role="status">{t.partConflict}</p>
          <details><summary>{t.savedPart}</summary><textarea readonly aria-label={t.savedPart} value={oldPart} rows="5"></textarea></details>
          <div class="draft-actions">
            <button type="button" disabled={busy} onclick={() => importReply(true)}>{t.replacePart}</button>
            <button type="button" onclick={() => {conflict = undefined; reply = '';}}>{t.keepPart}</button>
          </div>
        {/if}
      </section>
    {/if}

    {#if draft && review}
      <div tabindex="-1" bind:this={reviewHeading}></div>
      <AiDraftReview {draft} {review} {snapshot} classes={mapClasses} busy={busy || !!published || !!handedOff} {lang}
        onInclude={include} onMap={map} onEdit={edit} onSaveWorkout={saveWorkout} onSuggestion={profileSuggestion} />
      <details class="draft-card">
        <summary>{t.raw}</summary>
        {#if editingJson}
          <form class="draft-form" onsubmit={saveJson}>
            <textarea spellcheck="false" aria-label={t.raw} rows="10" bind:value={editedJson}></textarea>
            <div class="draft-actions"><button disabled={busy}>{t.recheck}</button>
              <button type="button" onclick={() => editingJson = false}>{t.cancel}</button></div>
          </form>
        {:else}
          <textarea readonly aria-label={t.raw} rows="8" value={JSON.stringify(draft.proposal.document, null, 2)}></textarea>
          {#if !published && !handedOff}
            <div class="draft-actions"><button type="button" onclick={() => {
              editedJson = JSON.stringify(draft?.proposal.document, null, 2); editingJson = true;
            }}>{t.edit}</button></div>
          {/if}
        {/if}
        {#if draft.proposal.origin}
          <details><summary>{t.origin}</summary><textarea readonly aria-label={t.origin} rows="8"
            value={JSON.stringify(draft.proposal.origin, null, 2)}></textarea></details>
        {/if}
      </details>
    {/if}

    {#if findings.length}
      <section class="draft-card">
        <h2>{t.reviewFindings}</h2>
        {#each findings as row}
          <div class="draft-row" class:draft-attention={row.severity !== 'info'}>
            <strong>{t[row.severity]} · <code>{row.path}</code></strong><p>{finding(row)}</p>
          </div>
        {/each}
        {#if firstError}
          <details><summary>{t.correction}</summary>
            <textarea aria-label={t.correction} readonly rows="4" value={correction}></textarea>
            <div class="draft-actions"><button type="button" onclick={() => copy(correction)}>{t.correction}</button></div>
          </details>
        {/if}
      </section>
    {/if}

    {#if ready && !applied && !handedOff}
      <section class="draft-card">
        {#if handoff}
          <p>{t.handoffHelp}</p>
        {:else}
          {#if incumbent}
            <label class="draft-check"><input type="checkbox" checked={replaceId === incumbent.id}
              onchange={(event) => replaceId = event.currentTarget.checked ? incumbent!.id : ''} />
              {t.cutover} · {incumbent.title} · {ready.program?.start}</label>
            {#if preview?.changes.some(row => row.before && !row.after)}
              <details open><summary>{t.displaced}</summary>
                <ul>{#each preview.changes.filter(row => row.before && !row.after) as row}
                  <li>{row.before?.planned.placement.date} · {row.before?.planned.title}</li>
                {/each}</ul>
              </details>
            {/if}
          {/if}
          {#if !preview && (!incumbent || replaceId)}<p>{t.invalid}</p>{/if}
          {#each preview?.findings ?? [] as row (row.key)}
            <p>{t.warning} · {row.date} · {row.title}{row.other ? ' / ' + row.other + ' · ' + row.minutes + ' ' + t.minutes : ''}</p>
          {/each}
          {#if !online}<p>{t.online}</p>{/if}
        {/if}
        <div class="draft-actions"><button class="studio-primary" disabled={busy || editingJson || !!error || (!handoff && (!preview || !online))}
          type="button" onclick={approve}>{busy ? t.working : handoff ? t.handoff : t.apply}</button></div>
      </section>
    {/if}
  {:else}
    <p>{t.loading}</p>
  {/if}
  {#if notice}<p role="status" class="draft-notice">{t[notice]}</p>{/if}
</div>

<style>
  .draft-workspace { display: grid; gap: 1rem; min-width: 0; max-width: 54rem; }
  .draft-workspace :global(.draft-card) { display: grid; gap: .75rem; min-width: 0; padding: clamp(.8rem, 2vw, 1.15rem);
    background: var(--panel); border: 1px solid var(--border); border-radius: 14px; }
  .draft-workspace :global(h2), .draft-workspace :global(h3), .draft-workspace :global(p) { margin: 0; overflow-wrap: anywhere; }
  .draft-workspace :global(p) { color: var(--muted); white-space: pre-line; }
  .draft-workspace :global(.draft-form), .draft-workspace :global(label), .draft-workspace :global(.draft-row) { display: grid; gap: .45rem; min-width: 0; }
  .draft-workspace :global(.draft-fields), .draft-workspace :global(.draft-stat) { display: grid; gap: .65rem;
    grid-template-columns: repeat(auto-fit, minmax(min(100%, 13rem), 1fr)); }
  .draft-workspace :global(.draft-stat) { margin: 0; gap: .3rem; }
  .draft-workspace :global(.draft-stat > div), .draft-workspace :global(.draft-row) { padding: .65rem .75rem;
    border: 1px solid var(--border); border-radius: 9px; overflow-wrap: anywhere; }
  .draft-workspace :global(.draft-stat dd) { font-weight: 700; font-size: 1.3rem; margin: 0; }
  .draft-workspace :global(.draft-actions) { display: flex; align-items: end; flex-wrap: wrap; gap: .5rem; }
  .draft-workspace :global(.draft-library label) { flex: 1 1 14rem; }
  .draft-workspace :global(select), .draft-workspace :global(input:not([type=checkbox])), .draft-workspace :global(textarea) {
    min-height: 44px; min-width: 0; width: 100%; box-sizing: border-box; }
  .draft-workspace :global(textarea) { resize: vertical; }
  .draft-workspace :global(textarea[spellcheck=false]), .draft-workspace :global(textarea[readonly]) { font-family: monospace; }
  .draft-workspace :global(button), .draft-workspace :global(.draft-actions a), .draft-workspace :global(summary) {
    min-height: 44px; align-content: center; }
  .draft-workspace :global(summary) { cursor: pointer; overflow-wrap: anywhere; }
  .draft-workspace :global(.draft-check) { display: flex; gap: .55rem; align-items: center; min-height: 44px; overflow-wrap: anywhere; }
  .draft-workspace :global(.draft-check input) { accent-color: var(--accent); width: 1.1rem; height: 1.1rem; flex: 0 0 auto; }
  .draft-workspace :global([aria-pressed=true]) { border-color: var(--accent); color: var(--accent); }
  .draft-workspace :global(h3[tabindex="-1"]) { scroll-margin-top: 1rem; }
  .draft-workspace :global(details .draft-row + .draft-row) { margin-top: .4rem; }
  .draft-workspace :global(.draft-attention) { border-inline-start: .2rem solid var(--accent); }
  .draft-notice { color: var(--accent); }
</style>
