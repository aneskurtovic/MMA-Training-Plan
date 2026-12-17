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
