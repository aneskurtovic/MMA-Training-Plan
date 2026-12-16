<script lang="ts">
  import type {Locale} from '../shell';
  import {profileCopy} from './copy';
  import {dateInZone, inputText, type ClassInput, type Commitment, type Profile} from './model';

  let {lang, profile, commitments, saving, addClub, addClass}: {
    lang: Locale; profile: Profile; commitments: Commitment[]; saving: boolean;
    addClub: (name: string) => Promise<boolean>;
    addClass: (entry: ClassInput) => Promise<boolean>;
  } = $props();

  const messages = $derived(profileCopy[lang]);
  const date = $derived(dateInZone(profile.timezone));

  async function saveClub(event: SubmitEvent) {
    event.preventDefault();
    const form = event.currentTarget as HTMLFormElement;
    const name = inputText(new FormData(form), 'club');
    if (name && await addClub(name)) form.reset();
  }

  async function saveClass(event: SubmitEvent) {
    event.preventDefault();
    const form = event.currentTarget as HTMLFormElement;
    const data = new FormData(form);
    const title = inputText(data, 'title');
    if (!title) return;
    const minutes = inputText(data, 'minutes');
    if (await addClass({
      title, date: inputText(data, 'date'), time: inputText(data, 'time'),
      minutes: minutes ? Number(minutes) : null, membershipId: inputText(data, 'club') || null,
    })) form.reset();
  }
</script>

<details class="athlete-card">
  <summary>{messages.clubs} <small>{messages.optional}</small></summary>
  {#if profile.memberships.length}
    <ul class="athlete-list">
      {#each profile.memberships as club (club.id)}
        <li>{club.name}</li>
      {/each}
    </ul>
  {/if}
  <form class="athlete-fields" onsubmit={saveClub}>
    <label>{messages.clubName}<input name="club" maxlength="120" required /></label>
    <button type="submit" disabled={saving}>{messages.addClub}</button>
  </form>

  <form class="athlete-fields" onsubmit={saveClass}>
    <p>{messages.clubHelp}</p>
    {#if commitments.length}
      <ul class="athlete-list">
        {#each commitments as commitment (commitment.id)}
          <li>
            {commitment.title}
            {#if commitment.membershipId}
              <small>{profile.memberships.find(club => club.id === commitment.membershipId)?.name}</small>
            {/if}
          </li>
        {/each}
      </ul>
    {/if}
    <label>{messages.classTitle}<input name="title" maxlength="120" required /></label>
    {#if profile.memberships.length}
      <label>{messages.classClub}
        <select name="club">
          <option value="">{messages.noClub}</option>
          {#each profile.memberships as club (club.id)}
            <option value={club.id}>{club.name}</option>
          {/each}
        </select>
      </label>
    {/if}
    <div class="athlete-pair">
      <label>{messages.classDate}<input type="date" name="date" value={date} required /></label>
      <label>{messages.classTime}<input type="time" name="time" /></label>
    </div>
    <label>{messages.classMinutes}<input type="number" name="minutes" min="1" max="1440" /></label>
    <button type="submit" disabled={saving}>{messages.addClass}</button>
  </form>
</details>
