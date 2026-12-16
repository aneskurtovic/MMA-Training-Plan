<script lang="ts">
  import type {Locale} from '../shell';
  import {profileCopy, questionnaireCopy} from './copy';
  import {inputText, questionnaireNumbers, questionnaireText, type Profile, type Questionnaire} from './model';

  let {profile, lang, saving, onSave}: {
    profile: Profile; lang: Locale; saving: boolean; onSave: (answer: Questionnaire) => void;
  } = $props();
  const messages = $derived(profileCopy[lang]);
  const labels = $derived(questionnaireCopy[lang]);
  const physical = ['sex', 'limitations', 'competition', 'stance'] as const;
  const physicalFields = new Set<string>(physical);
  const trainingFields = questionnaireText.filter(key => !physicalFields.has(key));

  function submit(event: SubmitEvent) {
    event.preventDefault();
    const form = new FormData(event.currentTarget as HTMLFormElement);
    const answer: Questionnaire = {};
    for (const key of questionnaireText) {
      const value = inputText(form, key);
      if (value) answer[key] = value;
    }
    for (const key of ['daysPerWeek', 'sessionMinutes', 'age'] as const) {
      const value = inputText(form, key);
      if (value) answer[key] = Number(value);
    }
    const height = Number(inputText(form, 'height'));
    if (height > 0) answer.height = {value: height, unit: form.get('heightUnit') === 'in' ? 'in' : 'cm'};
    const targetWeight = Number(inputText(form, 'targetWeight'));
    if (targetWeight > 0) answer.targetWeight = {value: targetWeight, unit: form.get('targetWeightUnit') === 'lb' ? 'lb' : 'kg'};
    onSave(answer);
  }
</script>

{#snippet numeric(key: keyof typeof questionnaireNumbers)}
  <label>{labels[key]}
    <input type="number" name={key} {...questionnaireNumbers[key]} value={profile.questionnaire?.[key] ?? ''} />
  </label>
{/snippet}

<details class="athlete-card">
  <summary>{messages.details} <small>{messages.optional}</small></summary>
  <form class="athlete-fields" onsubmit={submit}>
    <p>{messages.detailsHelp}</p>
    <div class="athlete-pair">
      {@render numeric('daysPerWeek')}
      {@render numeric('sessionMinutes')}
    </div>
    {#each trainingFields as key}
      <label>{labels[key]}
        <textarea rows="2" name={key} maxlength="1000" value={profile.questionnaire?.[key] ?? ''}></textarea>
      </label>
    {/each}
    <details class="athlete-fields">
      <summary>{labels.physical}</summary>
      {@render numeric('age')}
      <div class="athlete-pair">
        <label>{labels.height}
          <input type="number" name="height" min="0.01" step="any" value={profile.questionnaire?.height?.value ?? ''} />
        </label>
        <label>{messages.unit}
          <select name="heightUnit" value={profile.questionnaire?.height?.unit ?? (profile.units === 'metric' ? 'cm' : 'in')}>
            <option value="cm">cm</option><option value="in">in</option>
          </select>
        </label>
      </div>
      <div class="athlete-pair">
        <label>{labels.targetWeight}
          <input type="number" name="targetWeight" min="0.01" step="any" value={profile.questionnaire?.targetWeight?.value ?? ''} />
        </label>
        <label>{messages.unit}
          <select name="targetWeightUnit" value={profile.questionnaire?.targetWeight?.unit ?? (profile.units === 'metric' ? 'kg' : 'lb')}>
            <option value="kg">kg</option><option value="lb">lb</option>
          </select>
        </label>
      </div>
      {#each physical as key}
        <label>{labels[key]}
          <textarea rows="2" name={key} maxlength="1000" value={profile.questionnaire?.[key] ?? ''}></textarea>
        </label>
      {/each}
    </details>
    <button class="studio-primary" type="submit" disabled={saving}>{messages.save}</button>
  </form>
</details>
