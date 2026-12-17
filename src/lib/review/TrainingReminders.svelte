<script lang="ts">
  import {onMount} from 'svelte';
  import type {Locale} from '../shell';
  import {obligationState} from '../plans/lifecycle';
  import {campHold, holdsDate} from '../plans/types';
  import {planningReminderTime, reminderSettingsKey, timeInZone} from './reminder-time';
  import {localDate, occurrenceHash, type Occurrence, type Planner, type Snapshot} from '../training/planner';

  const kinds = ['morning', 'upcoming', 'logs', 'review', 'phase', 'ending', 'weight'] as const;
  type Kind = typeof kinds[number];
  type Preferences = Partial<Record<Kind | 'planning', string>>;
  type Notice = {kind: Kind; id: string; link: string; detail?: string};
  const defaults: Record<Kind, string> = {
    morning: '07:00', upcoming: '30', logs: '20:00', review: '08:00', phase: '08:00', ending: '08:00', weight: '08:00',
  };
  let {model, lang, account, settings}: {
    model: Planner; lang: Locale; account: string; settings: boolean;
  } = $props();
  let snapshot = $state.raw<Snapshot>();
  let clock = $state(new Date());
  let prefs = $state.raw<Preferences>({});
  let dismissed = $state.raw<Record<string, string>>({});
  let failure = $state(false);
  const storageKey = $derived(reminderSettingsKey(account));
  const t = $derived(lang === 'bs' ? {
    title: 'Podsjetnici', help: 'Podsjetnici se prikazuju u aplikaciji na ovom uređaju, prema vremenskoj zoni profila.',
    morning: 'Jutarnji pregled', upcoming: 'Predstojeći treninzi', logs: 'Treninzi bez zapisa', review: 'Sedmični pregled',
    phase: 'Početak naredne faze', ending: 'Završetak plana', weight: 'Evidencija težine',
    planning: 'Podsjetnik za planiranje naredne sedmice', time: 'Vrijeme', lead: 'Minuta prije treninga',
    open: 'Otvori', dismiss: 'Sakrij', failed: 'Postavke podsjetnika se nisu mogle sačuvati.',
  } : {
    title: 'Reminders', help: 'Reminders appear in the app on this device, using your profile time zone.',
    morning: 'Morning briefing', upcoming: 'Upcoming sessions', logs: 'Unresolved training logs', review: 'Weekly review',
    phase: 'Phase transitions', ending: 'Plan ending', weight: 'Weight logging',
    planning: 'Next-week planning reminder', time: 'Time', lead: 'Minutes before the session',
    open: 'Open', dismiss: 'Dismiss', failed: 'Reminder settings could not be saved.',
  });
  const notices = $derived(snapshot && !settings ? currentNotices(snapshot, clock, prefs) : []);

  function minutes(time: string) {
    const [hour, minute] = time.split(':').map(Number);
    return hour * 60 + minute;
  }

  function currentNotices(state: Snapshot, now: Date, values: Preferences): Notice[] {
    const zone = state.profile?.timezone ?? model.timezone;
    const today = localDate(zone, now);
    const time = timeInZone(now, zone);
    const week = model.monday(today);
    const items = (model.readOccurrences(state, {start: model.shift(today, -1), end: model.shift(today, 1)}) as Occurrence[])
      .filter(row => row.status === 'planned' && !row.replacement && !state.logs.some(log => log.sessionId === row.id)
        && obligationState(model, state, row) === 'eligible');
    const current = items.filter(row => row.planned.placement.date === today && row.planned.placement.kind !== 'week');
    const active = state.plans.find(row => row.status === 'active' && !campHold(row)
      && row.start <= today && row.end >= today && !row.suspensions?.some(hold => holdsDate(hold, today)));
    const phase = active?.phases?.find(row => row.start === today);
    const result: Notice[] = [];
    function add(kind: Kind, id: string, link: string, detail?: string) {
      if (values[kind] && time >= values[kind]) result.push({kind, id, link, detail});
    }
    if (current.length) add('morning', today, '#today');
    if (values.upcoming) {
      for (const item of items) {
        const {placement, timezone, title} = item.planned;
        if (placement.kind !== 'exact') continue;
        const local = localDate(timezone, now);
        const days = (Date.parse(placement.date) - Date.parse(local)) / 86400000;
        const remaining = days * 1440 + minutes(placement.time) - minutes(timeInZone(now, timezone));
        if (remaining >= 0 && remaining <= Number(values.upcoming)) {
          result.push({kind: 'upcoming', id: item.id + ':' + placement.date + ':' + placement.time, link: occurrenceHash(item.id), detail: title});
        }
      }
    }
    if (items.some(row => row.planned.placement.kind !== 'week'
      && (row.planned.placement.date === model.shift(today, -1)
        || row.planned.placement.date === today && row.planned.placement.kind === 'exact' && row.planned.placement.time <= time))) {
      add('logs', today, '#week:' + week);
    }
    if (today === week) add('review', week, '#week:' + model.shift(week, -7));
    if (active && phase) add('phase', active.id + ':' + phase.start, '#plan:' + active.id, phase.name);
    if (active && active.end <= model.shift(today, 2)) add('ending', active.id + ':' + active.end, '#plan:' + active.id, active.title);
    const weights = (state.profile as {weights?: {date: string}[]} | null)?.weights ?? [];
    if (today === week && !weights.some(weight => weight.date === today)) add('weight', today, '#weight');
    return result.filter(notice => !dismissed[notice.kind + ':' + notice.id]);
  }

  function readPreferences() {
    try {
      const data = JSON.parse(localStorage.getItem(storageKey) ?? '{}');
      prefs = data.prefs ?? {};
      dismissed = data.dismissed ?? {};
    } catch {
      failure = true;
    }
  }

  function store(values: Preferences, hidden: Record<string, string>) {
    try {
      localStorage.setItem(storageKey, JSON.stringify({prefs: values, dismissed: hidden}));
      prefs = values;
      dismissed = hidden;
      failure = false;
      dispatchEvent(new Event('sylar:reminders-change'));
    } catch {
      failure = true;
    }
  }

  function setPreference(kind: Kind | 'planning', value?: string) {
    const next = {...prefs};
    if (value) next[kind] = value;
    else delete next[kind];
    store(next, dismissed);
  }

  async function enablePlanning(enabled: boolean) {
    for (let attempt = 0; attempt < 3; attempt++) {
      try {
        const current = await model.load(account) as Snapshot;
        await model.commit({...current, weekReminder: enabled}, current.revision, account);
        failure = false;
        dispatchEvent(new Event('sylar:local-change'));
        return;
      } catch (error) {
        if (!(error instanceof Error) || error.message !== 'stale') break;
      }
    }
    failure = true;
    await refresh();
  }

  function dismiss(notice: Notice) {
    const today = localDate(snapshot?.profile?.timezone ?? model.timezone, clock);
    const recent = Object.fromEntries(Object.entries(dismissed).filter(([, date]) => date >= model.shift(today, -35)));
    store(prefs, {...recent, [notice.kind + ':' + notice.id]: today});
  }

  async function refresh() {
    clock = new Date();
    try {
      const saved = await model.load(account) as Snapshot;
      if (!snapshot || snapshot.revision <= saved.revision) snapshot = saved;
    } catch {
      // Reminders wait until the planner is available.
    }
  }

  onMount(() => {
    const events = ['focus', 'sylar:local-change', 'sylar:cloud-change'];
    const storageChanged = (event: StorageEvent) => { if (event.key === storageKey) readPreferences(); };
    readPreferences();
    void refresh();
    for (const event of events) window.addEventListener(event, refresh);
    window.addEventListener('storage', storageChanged);
    const timer = setInterval(() => { clock = new Date(); }, 15000);
    return () => {
      for (const event of events) window.removeEventListener(event, refresh);
      window.removeEventListener('storage', storageChanged);
      clearInterval(timer);
    };
  });
</script>

{#if settings}
  <details class="studio-card reminder-settings">
    <summary>{t.title}</summary>
    <p>{t.help}</p>
    {#if snapshot}
      <div class="reminder-setting">
        <label>
          <input type="checkbox" checked={snapshot.weekReminder}
            onchange={(event) => { void enablePlanning(event.currentTarget.checked); }} />
          {t.planning}
        </label>
        {#if snapshot.weekReminder}
          <label>{t.time}
            <input type="time" value={prefs.planning ?? planningReminderTime(account)}
              onchange={(event) => { if (event.currentTarget.value) setPreference('planning', event.currentTarget.value); }} />
          </label>
        {/if}
      </div>
    {/if}
    {#each kinds as kind}
      <div class="reminder-setting">
        <label>
          <input type="checkbox" checked={Boolean(prefs[kind])}
            onchange={(event) => setPreference(kind, event.currentTarget.checked ? defaults[kind] : undefined)} />
          {t[kind]}
        </label>
        {#if prefs[kind]}
          <label>
            {#if kind === 'upcoming'}
              {t.lead}
              <select value={prefs[kind]} onchange={(event) => setPreference(kind, event.currentTarget.value)}>
                {#each ['5', '15', '30', '60'] as lead}<option value={lead}>{lead}</option>{/each}
              </select>
            {:else}
              {t.time}
              <input type="time" value={prefs[kind]} onchange={(event) => { if (event.currentTarget.value) setPreference(kind, event.currentTarget.value); }} />
            {/if}
          </label>
        {/if}
      </div>
    {/each}
    {#if failure}<p role="alert">{t.failed}</p>{/if}
  </details>
{:else if notices.length}
  <section class="studio-card reminder-notices" aria-label={t.title}>
    {#each notices as notice (notice.kind + ':' + notice.id)}
      <div class="reminder-setting">
        <span><strong>{t[notice.kind]}</strong>{notice.detail ? ' · ' + notice.detail : ''}</span>
        <div class="studio-account-actions">
          <a href={notice.link}>{t.open}</a>
          <button type="button" onclick={() => dismiss(notice)}>{t.dismiss}</button>
        </div>
      </div>
    {/each}
  </section>
{/if}

<style>
  .reminder-settings summary { cursor: pointer; min-height: 2.75rem; align-content: center; }
  .reminder-setting { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: .5rem 1rem; padding-block: .3rem; }
  .reminder-setting label { display: flex; align-items: center; gap: .5rem; min-height: 2.75rem; }
  .reminder-setting label input[type="checkbox"] { width: 1.25rem; height: 1.25rem; }
  .reminder-notices { overflow-wrap: anywhere; }
</style>
