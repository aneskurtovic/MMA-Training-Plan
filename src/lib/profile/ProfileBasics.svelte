<script lang="ts">
  import {untrack} from 'svelte';
  import type {Locale} from '../shell';
  import {experienceOptions, profileCopy} from './copy';
  import {inputText, type Profile, type TrainingStatus, type Units} from './model';

  type Answers = Pick<Profile, 'trainingStatus' | 'currentTraining' | 'experience' | 'timezone' | 'units'>;
  let {lang, profile, setup, saving, onSave, onProgress}: {
    lang: Locale;
    profile: Profile;
    setup: boolean;
    saving: boolean;
    onSave: (answers: Answers) => void;
    onProgress: (patch: Partial<Answers>) => void;
  } = $props();

  const messages = $derived(profileCopy[lang]);
  let status = $state<TrainingStatus | ''>(untrack(() =>
    profile.trainingStatus ?? (profile.currentTraining === null ? '' : profile.currentTraining.length ? 'active' : 'getting-started')));
  let activities = $state(untrack(() => profile.currentTraining?.join(', ') ?? ''));
  const statuses = ['active', 'getting-started', 'returning'] as const;
  const zones = Intl.supportedValuesOf('timeZone');

  function currentTraining(nextStatus: TrainingStatus | '') {
    if (!nextStatus) return null;
    if (nextStatus !== 'active') return [];
    const labels = [...new Set(activities.split(',').map(item => item.trim()).filter(Boolean))];
    return labels.length ? labels : null;
  }

  function trainingChanged(nextStatus: TrainingStatus | '') {
    if (!setup || !nextStatus) return;
    onProgress({trainingStatus: nextStatus, currentTraining: currentTraining(nextStatus)});
  }

  function save(event: SubmitEvent) {
    event.preventDefault();
    const form = new FormData(event.currentTarget as HTMLFormElement);
    const experience = inputText(form, 'experience');
    const training = currentTraining(status);
    if (!status || training === null || !experience) return;
    onSave({
      trainingStatus: status, currentTraining: training, experience,
      timezone: inputText(form, 'timezone'), units: inputText(form, 'units') as Units,
    });
  }
</script>

<form class="athlete-card athlete-fields" onsubmit={save}>
  {#if !setup}<h2>{messages.basics}</h2>{/if}
  <fieldset>
    <legend>{messages.activities}</legend>
    <div class="athlete-options">
      {#each statuses as choice}
        <label class="athlete-option">
          <input type="radio" name="trainingStatus" value={choice} required bind:group={status} onchange={() => trainingChanged(choice)} />
          {messages[choice]}
        </label>
      {/each}
    </div>
    {#if status === 'active'}
      <label>
        {messages.activityList}
        <input name="activities" type="text" required pattern=".*[^,\s].*" maxlength="120" placeholder={messages.activityExample} bind:value={activities} onchange={() => trainingChanged(status)} />
      </label>
    {/if}
  </fieldset>

  <label>
    {messages.experience}
    <select name="experience" required value={profile.experience ?? ''} onchange={(event) => {
      if (setup) onProgress({experience: event.currentTarget.value || null});
    }}>
      <option value="">{messages.choose}</option>
      {#if profile.experience && !experienceOptions.some(value => value === profile.experience)}
        <option value={profile.experience}>{profile.experience === 'intermediate' ? messages.intermediate : profile.experience}</option>
      {/if}
      {#each experienceOptions as experience}
        <option value={experience}>{messages[experience]}</option>
      {/each}
    </select>
  </label>

  <div class="athlete-pair">
    <label>
      {messages.timezone}
      <select name="timezone" value={profile.timezone} onchange={(event) => {
        if (setup) onProgress({timezone: event.currentTarget.value});
      }}>
        {#if !zones.includes(profile.timezone)}
          <option value={profile.timezone}>{profile.timezone}</option>
        {/if}
        {#each zones as zone}
          <option value={zone}>{zone}</option>
        {/each}
      </select>
    </label>
    <label>
      {messages.units}
      <select name="units" value={profile.units} onchange={(event) => {
        if (setup) onProgress({units: event.currentTarget.value as Units});
      }}>
        <option value="metric">{messages.metric}</option>
        <option value="imperial">{messages.imperial}</option>
      </select>
    </label>
  </div>

  <button class="studio-primary" type="submit" disabled={saving}>{setup ? messages.next : messages.save}</button>
</form>
