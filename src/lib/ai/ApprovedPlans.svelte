<script lang="ts">
  import {onMount} from 'svelte';
  import type {Locale} from '../shell';
  import {displayDate, occurrenceHash, type Planner} from '../training/planner';
  import {firstWorkout, type PlanningSnapshot} from './activation';
  import {activationCopy} from './activation-copy';

  let {model, lang}: {model: Planner; lang: Locale} = $props();
  let snapshot = $state.raw<PlanningSnapshot>();
  const plans = $derived((snapshot?.plans ?? []).filter(plan => plan.requestId)
    .toSorted((a, b) => b.start.localeCompare(a.start)));
  const t = $derived(activationCopy[lang]);
  const date = (value: string) => displayDate(value, lang, {weekday: undefined, year: 'numeric'});

  async function refresh() {
    const next = await model.load().catch(() => undefined) as PlanningSnapshot | undefined;
    if (next && (!snapshot || next.revision >= snapshot.revision)) snapshot = next;
  }

  onMount(() => {
    void refresh();
    const events = ['sylar:local-change', 'sylar:cloud-change'];
    for (const name of events) window.addEventListener(name, refresh);
    return () => {
      for (const name of events) window.removeEventListener(name, refresh);
    };
  });
</script>

{#if plans.length}
  <section class="approved-plans" aria-label={t.plan}>
    <h1>{t.plan}</h1>
    {#each plans as plan (plan.id)}
      {@const workout = snapshot ? firstWorkout(snapshot, plan.id) : undefined}
      <article class="studio-card">
        <h2>{plan.title}</h2>
        <p>{date(plan.start)} – {date(plan.end)} · {t[plan.status]}</p>
        {#if plan.goal}<p>{plan.goal}</p>{/if}
        <details>
          <summary>{t.guidance}</summary>
          {#if plan.handbook}
            <dl>
              {#each Object.entries(plan.handbook) as [name, value]}
                {#if value.length}
                  <dt>{t.handbook[name as keyof typeof t.handbook]}</dt>
                  <dd>{Array.isArray(value) ? value.join(', ') : value}</dd>
                {/if}
              {/each}
              {#if plan.phases?.length}
                <dt>{t.phases}</dt>
                {#each plan.phases as part}
                  <dd>{part.name} · {date(part.start)} – {date(part.end)}</dd>
                {/each}
              {/if}
            </dl>
          {/if}
          {#each plan.weeks ?? [] as week (week.start)}
            <h3>{week.focus}</h3>
            <p>{date(week.start)} – {date(week.end)}</p>
            {#if week.priorities.length}<ul>{#each week.priorities as item}<li>{item}</li>{/each}</ul>{/if}
          {/each}
        </details>
        {#if workout}<a href={occurrenceHash(workout.id)}>{t.workout}</a>{/if}
      </article>
    {/each}
  </section>
{/if}

<style>
  .approved-plans { display: grid; gap: .8rem; margin-block-end: 1.3rem; max-width: 54rem; }
  h2, h3, p, dd { margin: 0; overflow-wrap: anywhere; }
  dl { display: grid; gap: .35rem; }
  dt { font-weight: 700; }
  dd { margin: 0 0 .4rem; }
  a { color: var(--accent); min-height: 44px; align-content: center; }
</style>
