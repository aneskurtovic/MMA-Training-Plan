export type Locale = 'en' | 'bs';

export const destinations = ['today', 'week', 'plan', 'ai'] as const;
export type Destination = typeof destinations[number];
export type Feature = Destination | 'weight' | 'profile';

const routes: Record<string, Feature> = {
  today: 'today', week: 'week', plan: 'plan', ai: 'ai', weight: 'weight', profile: 'profile',
  calendar: 'week', review: 'week', periods: 'plan', library: 'plan', locations: 'profile', data: 'profile',
};

export function featureFor(hash: string): Feature {
  const route = hash.slice(1);
  if (route.startsWith('today:')) return 'today';
  if (route.startsWith('week:')) return 'week';
  if (route.startsWith('plan:')) return 'plan';
  if (route.startsWith('ai:')) return 'ai';
  return Object.hasOwn(routes, route) ? routes[route] : 'today';
}

export const icons = {
  today: 'M19 12a7 7 0 1 1-14 0 7 7 0 1 1 14 0 M12 2v3m0 14v3M2 12h3m14 0h3 M14 12a2 2 0 1 1-4 0 2 2 0 1 1 4 0',
  week: 'M5 5h14q2 0 2 2v12q0 2-2 2H5q-2 0-2-2V7q0-2 2-2 M7 3v4m10-4v4M3 10h18M8 14h1m3 0h1m3 0h1M8 17h1m3 0h1',
  plan: 'M12 7q-5-4-10-2v14q5-2 10 2 5-4 10-2V5q-5-2-10 2v14',
  ai: 'M10 4q1 9 9 9-8 1-9 9-1-8-9-9 8 0 9-9ZM19 2v6m-3-3h6',
  weight: 'M6 3h12q3 0 3 3v12q0 3-3 3H6q-3 0-3-3V6q0-3 3-3ZM7 8q5-3 10 0l-2 4H9L7 8Zm5 4 1-3',
  profile: 'M16 8a4 4 0 1 1-8 0 4 4 0 0 1 8 0ZM4 21v-2a7 7 0 0 1 7-7h2a7 7 0 0 1 7 7v2',
};

export const copy = {
  en: {
    headline: 'Plan and track your training',
    description: 'Keep workouts, club classes and training logs in one place.',
    signIn: 'Continue with Google',
    unavailable: 'Google sign-in is currently unavailable.',
    signInFailed: 'Google sign-in was interrupted. Try again to continue.',
    checkFailed: 'Could not check account access. Try again when online.',
    plannerFailed: 'Could not open your planner. Try again.',
    tryAgain: 'Try again',
    language: 'Language',
    navigation: 'Main navigation',
    skip: 'Skip to content',
    today: 'Today', week: 'Week', plan: 'Plan', ai: 'AI', weight: 'Weight', profile: 'Profile',
    plannerTools: 'Planner tools',
    campReference: 'Camp reference',
    account: 'Account',
    signOut: 'Sign out',
    switchAccount: 'Switch account',
    recovery: 'Sign in with the same Google account to recover edits saved on this device.',
    deleted: 'Your SYLAR account was permanently deleted.',
    deleteAccount: 'Delete SYLAR account',
    deleteDetails: 'Deletion permanently removes your SYLAR profile, training history, plans and drafts, and signs out every device. Offline devices clear their saved copy when they reconnect. Your Google account and external AI conversations are separate.',
    verifyGoogle: 'Confirm with Google',
    verifyAgain: 'Confirm again with the same Google account to continue.',
    permanentDelete: 'Permanently delete',
    cancel: 'Cancel',
    error: 'The account action failed. Try again while online.',
    offline: 'Offline. Changes stay on this device.',
    syncing: 'Syncing…', synced: 'Account synced', retry: 'Sync unavailable. Changes stay on this device.',
    'signed-out': 'Sign in to resume sync.', loading: 'Checking account…',
    conflict: 'Some changes need your review.',
    rememberDevice: 'Remember this device',
    rememberHelp: 'Open your saved training offline for up to 14 days since the last sync. Anyone using this unlocked device can see it.',
    copyGuest: 'Copy guest training into this account',
    confirmGuest: 'Copy this browser’s guest plans and logs into your account?',
    confirmSignOut: 'Changes on this device may still be waiting to sync. Sign in again here to sync them. Sign out?',
    syncNow: 'Sync now',
  },
  bs: {
    headline: 'Planiraj i prati treninge',
    description: 'Samostalni treninzi, treninzi u klubu i evidencija na jednom mjestu.',
    signIn: 'Nastavi s Googleom',
    unavailable: 'Prijava putem Googlea trenutno nije dostupna.',
    signInFailed: 'Prijava putem Googlea je prekinuta. Pokušaj ponovo.',
    checkFailed: 'Provjera pristupa računu nije uspjela. Pokušaj ponovo uz internetsku vezu.',
    plannerFailed: 'Planer se nije mogao otvoriti. Pokušaj ponovo.',
    tryAgain: 'Pokušaj ponovo',
    language: 'Jezik',
    navigation: 'Glavna navigacija',
    skip: 'Preskoči na sadržaj',
    today: 'Danas', week: 'Sedmica', plan: 'Plan', ai: 'AI', weight: 'Težina', profile: 'Profil',
    plannerTools: 'Alati planera',
    campReference: 'Vodič za pripreme',
    account: 'Račun',
    signOut: 'Odjavi se',
    switchAccount: 'Promijeni račun',
    recovery: 'Prijavi se istim Google računom da vratiš izmjene sačuvane na ovom uređaju.',
    deleted: 'Tvoj SYLAR račun je trajno izbrisan.',
    deleteAccount: 'Izbriši SYLAR račun',
    deleteDetails: 'Brisanje trajno uklanja tvoj SYLAR profil, historiju treninga, planove i nacrte te te odjavljuje sa svih uređaja. Uređaji bez interneta brišu sačuvanu kopiju nakon ponovnog povezivanja. Tvoj Google račun i razgovori s vanjskim AI servisima su odvojeni.',
    verifyGoogle: 'Potvrdi putem Googlea',
    verifyAgain: 'Za nastavak potvrdi prijavu istim Google računom.',
    permanentDelete: 'Trajno izbriši',
    cancel: 'Otkaži',
    error: 'Radnja nije uspjela. Pokušaj ponovo uz internetsku vezu.',
    offline: 'Izvan mreže. Izmjene ostaju na ovom uređaju.',
    syncing: 'Sinhronizacija…', synced: 'Račun je sinhronizovan',
    retry: 'Sinhronizacija nije dostupna. Izmjene ostaju na ovom uređaju.',
    'signed-out': 'Prijavi se za nastavak sinhronizacije.', loading: 'Provjera računa…',
    conflict: 'Neke izmjene treba pregledati.',
    rememberDevice: 'Zapamti ovaj uređaj',
    rememberHelp: 'Otvori sačuvane treninge bez interneta do 14 dana od posljednje sinhronizacije. Svako ko koristi ovaj otključani uređaj može ih vidjeti.',
    copyGuest: 'Kopiraj treninge gosta u ovaj račun',
    confirmGuest: 'Kopirati planove i zapise gosta iz ovog preglednika u tvoj račun?',
    confirmSignOut: 'Izmjene na ovom uređaju možda još čekaju sinhronizaciju. Za sinhronizaciju se ponovo prijavi ovdje. Odjaviti se?',
    syncNow: 'Sinhronizuj sada',
  },
} as const;
