import {
  acceptPlanTransition, acceptRemote, accountStateVersion, backupData, commit, hasTrainingData,
  load, loadGuest, markSynced, rebaseSync, resolveSyncConflict, stageSync,
} from './model.js';

export function accountSync(userId, update) {
  let running;
  let queued = false;
  let stopped = false;
  let verified = false;
  let conflicts = [];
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
    if (stopped) return null;
    if (method === 'POST' && response.status === 422) return {conflict: false, data: {code: 'invalid'}};
    if (!response.ok && response.status !== 409) throw new Error('Sync failed');
    return {conflict: response.status === 409, data: await response.json()};
  }

  function changed() {
    dispatchEvent(new Event('sylar:cloud-change'));
  }

  async function transfer() {
    let local = await load(userId);
    conflicts = local.sync?.conflicts ?? [];
    if (!navigator.onLine) {
      verified = false;
      update('offline', conflicts);
      return;
    }
    update('syncing', conflicts);
    if (local.sync?.writeId) {
      const staged = await stageSync(local.revision, userId);
      if (!staged) {
        queued = true;
        return;
      }
      const flight = staged.sync.flight;
      const result = await request('PUT', flight);
      if (!result) return;
      if (result.conflict) {
        if (await rebaseSync(flight, result.data.revision, result.data.state, userId)) changed();
        queued = true;
        return;
      }
      await markSynced(flight, result.data.revision, userId);
      local = await load(userId);
      if (local.sync?.writeId) {
        queued = true;
        return;
      }
    }

    const result = await request('GET');
    if (!result) return;
    if (!local.sync?.snapshot || result.data.revision > local.sync.base) {
      if (await acceptRemote(local.revision, result.data.revision, result.data.state, userId)) changed();
      else {
        queued = true;
        return;
      }
    }
    const [latest, guest] = await Promise.all([load(userId), loadGuest().catch(() => null)]);
    if (stopped) return;
    conflicts = latest.sync?.conflicts ?? [];
    queued ||= Boolean(latest.sync?.writeId);
    verified = !queued;
    if (verified) update(conflicts.length ? 'conflict' : 'synced', conflicts,
      Boolean(guest && !hasTrainingData(latest) && hasTrainingData(guest)));
  }

  async function drain() {
    while (queued && !stopped) {
      queued = false;
      try {
        if (navigator.locks) await navigator.locks.request('sylar-sync:' + userId, transfer);
        else await transfer();
      } catch {
        verified = false;
        if (!stopped) update(navigator.onLine ? 'retry' : 'offline', conflicts);
        break;
      }
    }
  }

  function sync() {
    if (stopped) return Promise.resolve();
    queued = true;
    running ??= drain().finally(() => {
      running = undefined;
      if (queued && !stopped) void sync();
    });
    return running;
  }

  async function approve(requestId, reviewedRevision) {
    if (!navigator.onLine || stopped) return {code: 'online'};
    await sync();
    async function activate() {
      if (!verified || stopped) return {code: 'online'};
      const current = await load(userId);
      if (current.revision !== reviewedRevision) return {code: 'stale'};
      if (current.sync?.writeId || current.sync?.conflicts?.length || !current.sync?.base) return {code: 'pending'};
      const base = current.sync.base;
      const result = await request('POST', {requestId, revision: base});
      if (!result) return {code: 'online'};
      if (result.conflict) return {code: 'stale'};
      if (result.data.code) return result.data;
      const {planId, revision, state} = result.data;
      if (state && await acceptPlanTransition(current, revision, state, userId)) changed();
      return {planId};
    }
    const result = navigator.locks ? await navigator.locks.request('sylar-sync:' + userId, activate) : await activate();
    if (result?.planId || result?.code === 'stale') await sync();
    return result;
  }

  /** @param {string} [reviewedDate] Local calendar date used for the preview. */
  async function transition(command, reviewedRevision, accepted = [], reviewedDate) {
    if (!navigator.onLine || stopped) return {code: 'online'};
    await sync();
    async function apply() {
      if (!verified || stopped) return {code: 'online'};
      const current = await load(userId);
      if (current.revision !== reviewedRevision) return {code: 'stale'};
      if (current.sync?.writeId || current.sync?.conflicts?.length || !current.sync?.base) return {code: 'pending'};
      const result = await request('POST', {transition: command, revision: current.sync.base, accepted, reviewedDate});
      if (!result) return {code: 'online'};
      if (result.conflict) return {code: 'stale'};
      if (result.data.code || result.data.unchanged) return result.data;
      const {state, revision} = result.data;
      if (await acceptPlanTransition(current, revision, state, userId)) {
        changed();
        return {saved: true};
      }
      return {code: 'pending'};
    }
    const result = navigator.locks ? await navigator.locks.request('sylar-sync:' + userId, apply) : await apply();
    if (result?.saved || result?.code === 'stale' || result?.code === 'pending') await sync();
    return result;
  }

  async function resolve(reviewed, useLocal) {
    await sync();
    if (!verified || stopped) return;
    const resolved = await resolveSyncConflict(reviewed, useLocal, userId);
    if (resolved) changed();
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

  return {sync, approve, transition, resolve, copyGuest, stop() { stopped = true; }};
}
