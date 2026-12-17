export type RememberedUser = {id: string; name: string};

export const offlineDeviceKey = 'sylar-offline-device';
const trustDuration = 14 * 24 * 60 * 60 * 1000;

export function rememberedUser(): RememberedUser | null {
  try {
    const record = JSON.parse(localStorage.getItem(offlineDeviceKey) ?? 'null');
    return typeof record?.id === 'string' && typeof record.name === 'string' && record.expires > Date.now()
      ? {id: record.id, name: record.name} : null;
  } catch {
    return null;
  }
}

export function rememberUser(user: RememberedUser | null) {
  if (user) localStorage.setItem(offlineDeviceKey, JSON.stringify({...user, expires: Date.now() + trustDuration}));
  else localStorage.removeItem(offlineDeviceKey);
}

export function forgetRememberedAccount(id: string) {
  try {
    if (JSON.parse(localStorage.getItem(offlineDeviceKey) ?? 'null')?.id === id) rememberUser(null);
  } catch {
    // The next successful sign-in can replace a stale device record.
  }
}

export const statusPrefix = 'sylar-account-status:';

export function recordAccountStatus(id: string, status: string) {
  try {
    localStorage.setItem(statusPrefix + id, status);
  } catch {
    // The account can still be used on this tab.
  }
}

export async function recoverDeletedAccounts(purge: (id: string) => Promise<void>, only?: string) {
  const deleted: string[] = [];
  try {
    const keys = only ? [statusPrefix + only] : Object.keys(localStorage).filter(key => key.startsWith(statusPrefix));
    await Promise.allSettled(keys.map(async storageKey => {
      const key = localStorage.getItem(storageKey);
      if (!key) return;
      const response = await fetch('/api/account/status', {
        cache: 'no-store', credentials: 'omit', headers: {'x-sylar-account-status': key}, signal: AbortSignal.timeout(5000),
      });
      if (response.ok && (await response.json()).deleted) {
        const id = storageKey.slice(statusPrefix.length);
        deleted.push(id);
        await purge(id);
      }
    }));
  } catch {
    // Pending local data stays isolated until deletion is confirmed.
  }
  return deleted;
}
