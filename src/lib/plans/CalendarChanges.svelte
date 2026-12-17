<script lang="ts">
  import type { Locale } from '../shell';
  import { displayDate, type Occurrence, type Prescription } from '../training/planner';
  import { planCopy } from './copy';
  import type { Change, PlanWarning } from './lifecycle';

  let { changes, findings, lang }: { changes: Change[]; findings: PlanWarning[]; lang: Locale } = $props();
  const t = $derived(planCopy[lang]);
  const datePattern = /^\d{4}-\d{2}-\d{2}$/;

  function booking(row: Occurrence) {
    const { placement, title, duration } = row.planned;
    const timing = placement.kind === 'exact' ? placement.time
      : placement.kind === 'window' ? placement.start + '–' + placement.end : t[placement.kind];
    return [title, displayDate(placement.date, lang, {year: 'numeric'}), timing, duration === null ? '' : duration + ' min',
      t[row.priority ?? 'essential']].filter(Boolean).join(' · ');
  }
</script>

{#snippet prescription(label: string, row: Prescription)}
  <p><strong>{label}</strong>{row.notes ? ' · ' + row.notes : ''}</p>
  {#each row.steps ?? [] as step (step.id)}
    <p>{step.title}{step.target ? ' · ' + [step.target.count, step.target.reps].filter(value => value !== undefined).join(' × ') : ''}
      {step.target?.load !== undefined ? ' · ' + step.target.load + ' ' + (step.target.unit ?? '') : ''}
      {step.instructions ? ' · ' + step.instructions : ''}</p>
  {/each}
{/snippet}

{#if changes.length}
  <ul class="calendar-changes">
    {#each changes as { before, after, returning, classReference }}
      <li>
        <strong>{classReference ? after ? t.linkClass : t.unlinkClass : returning ? t.restoreWorkout
          : before && after ? t.changeWorkout : before ? t.outgoing : t.incoming}</strong>
        {#if before}<span>{booking(before)}</span>{/if}
        {#if after}<span>{booking(after)}</span>{/if}
        {#if before && after && (before.planned.notes || after.planned.notes || before.planned.steps?.length || after.planned.steps?.length)}
          <details>
            <summary>{t.prescriptions}</summary>
            {@render prescription(t.before, before.planned)}
            {@render prescription(t.after, after.planned)}
          </details>
        {/if}
      </li>
    {/each}
  </ul>
{:else}<p>{t.noChanges}</p>{/if}
{#each findings as finding (finding.key)}
  <p class="plan-message">{finding.title} · {datePattern.test(finding.date) ? displayDate(finding.date, lang) : ''} · {finding.other
    ? t.timeWarning + ' ' + finding.other + ' (' + finding.minutes + ' min)'
    : finding.key.startsWith('["rest"') ? t.restWarning : t.classWarning}</p>
{/each}

<style>
  .calendar-changes { display: grid; gap: .5rem; list-style: none; padding: 0; margin: 0; }
  li { display: grid; gap: .3rem; padding: .7rem; border: 1px solid var(--border); border-radius: 9px; overflow-wrap: anywhere; }
  span { color: var(--muted); }
</style>
