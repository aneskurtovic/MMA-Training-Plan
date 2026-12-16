import {acceptRemote, accountStateVersion, backupData, commit, hasTrainingData, load, loadGuest, markSynced, newState} from './model.js';

export function accountSync(userId, update) {
  let running;
  let queued = false;
  let stopped = false;
  let conflict = null;
  const headers = {'x-sylar-account': userId, 'x-sylar-planner-version': String(accountStateVersion)};

  async function request(method, body) {
    const response = await fetch('/api/planner', {
      method,
      cache: 'no-store',
      headers: body ? {...headers, 'content-type': 'application/json'} : headers,
      body: body ? JSON.stringify(body) : undefined,
      signal: AbortSignal.timeout(12000),
    });
    if (response.status === 401) {
      stopped = true;
      update('signed-out');
      return null;
    }
    if (!response.ok && response.status !== 409) throw new Error('Sync failed');
    return {conflict: response.status === 409, data: await response.json()};
  }

  function changed() {
    dispatchEvent(new Event('sylar:cloud-change'));
  }

  async function transfer() {
    if (!navigator.onLine) {
      update('offline', conflict);
      return;
    }
    update('syncing');
    const local = await load(userId);
    if (local.sync?.writeId) {
      const base = local.sync.base;
      const result = await request('PUT', {revision: base, writeId: local.sync.writeId, state: backupData(local)});
      if (!result) return;
      if (result.conflict) {
        conflict = result.data;
        update('conflict', conflict);
        return;
      }
      await markSynced(base, local.sync.writeId, result.data.revision, userId);
    } else {
      const result = await request('GET');
      if (!result) return;
      if (result.data.revision > (local.sync?.base ?? 0)) {
        if (await acceptRemote(local.revision, result.data.revision, result.data.state, false, userId)) changed();
        else queued = true;
      }
    }
    conflict = null;
    const [latest, guest] = await Promise.all([load(userId), loadGuest()]);
    queued ||= Boolean(latest.sync?.writeId);
    update('synced', null, !latest.sync?.writeId && !hasTrainingData(latest) && hasTrainingData(guest));
  }

  async function drain() {
    while (queued && !stopped) {
      queued = false;
      try {
        if (navigator.locks) await navigator.locks.request('sylar-sync:' + userId, transfer);
        else await transfer();
      } catch {
        update(navigator.onLine ? (conflict ? 'conflict' : 'retry') : 'offline', conflict);
        break;
      }
    }
  }

  function sync() {
    if (stopped) return Promise.resolve();
    queued = true;
    running ??= drain().finally(() => {
      running = undefined;
      if (queued) void sync();
    });
    return running;
  }

  async function useAccountCopy(serverRevision) {
    if (!conflict || conflict.revision !== serverRevision || !navigator.onLine) return;
    const local = await load(userId);
    const result = await request('GET');
    if (!result) return;
    if (result.data.revision !== serverRevision) {
      conflict = result.data;
      update('conflict', conflict);
      return;
    }
    if (await acceptRemote(local.revision, serverRevision, result.data.state ?? newState(true), true, userId)) {
      conflict = null;
      changed();
    }
    await sync();
  }

  async function copyGuest() {
    if (stopped || !navigator.onLine) return;
    const local = await load(userId);
    if (local.sync?.writeId || hasTrainingData(local)) return;
    const guest = await loadGuest();
    if (!hasTrainingData(guest)) return;
    const {version: _guestVersion, ...training} = backupData(guest);
    await commit({...local, ...training}, local.revision, userId);
    changed();
    await sync();
  }

  return {sync, useAccountCopy, copyGuest, stop() { stopped = true; }};
}
