export type SetupPath = 'ai' | 'manual' | 'tracking';
export type TrainingStatus = 'active' | 'getting-started' | 'returning';
export type Units = 'metric' | 'imperial';
export type WeightUnit = 'kg' | 'lb';
export type Weight = {id: string; date: string; value: number; unit: WeightUnit};

export const questionnaireText = [
  'pastActivities', 'primaryActivity', 'activityContext', 'priorities', 'goal', 'weeklyWindows',
  'restPreferences', 'clubSchedule', 'equipment', 'lifestyle', 'sex', 'limitations', 'competition', 'stance',
] as const;
export const questionnaireNumbers = {
  daysPerWeek: {min: 1, max: 7},
  sessionMinutes: {min: 1, max: 1440},
  age: {min: 1, max: 130},
} as const;

export type Questionnaire = Partial<Record<typeof questionnaireText[number], string>
  & Record<keyof typeof questionnaireNumbers, number>
  & {height: {value: number; unit: 'cm' | 'in'}; targetWeight: {value: number; unit: WeightUnit}}>;

export type Visit = {lastDate: string; invitationDate: string | null};
export type Profile = {
  setupPath: SetupPath | null;
  currentTraining: string[] | null;
  experience: string | null;
  timezone: string;
  units: Units;
  memberships: {id: string; name: string}[];
  weights: Weight[];
  trainingStatus?: TrainingStatus;
  questionnaire?: Questionnaire;
  visit?: Visit;
  temporaryTraining?: {id: string; value: string; start: string; end: string}[];
};

export type PlannerModel = typeof import('../../../planner/model.js');
type Placement = {kind: 'day'; date: string} | {kind: 'exact'; date: string; time: string};
type Prescription = {
  title: string; activity: string; category: 'combat-sports'; timezone: string;
  duration: number | null; notes: string; placement: Placement;
};
export type ClassInput = {title: string; date: string; time: string; minutes: number | null; membershipId: string | null};
export type Commitment = {id: string; title: string; membershipId: string | null};
export type ProfileSnapshot = {
  revision: number;
  profile: Profile | null;
  commitments: Commitment[];
  occurrences: {id: string; commitmentId: string; planId: null; status: 'planned'; original: Prescription; planned: Prescription}[];
};

export function suggestedProfile(): Profile {
  const region = new Intl.Locale(navigator.language).maximize().region;
  return {
    setupPath: null, currentTraining: null, experience: null, memberships: [], weights: [],
    timezone: Intl.DateTimeFormat().resolvedOptions().timeZone,
    units: region && ['US', 'LR', 'MM'].includes(region) ? 'imperial' : 'metric',
  };
}

export function profileComplete(profile: Profile | null): boolean {
  return !!profile && profile.currentTraining !== null && !!profile.experience;
}

export function dateInZone(zone: string, now = new Date()): string {
  const parts = new Intl.DateTimeFormat('en-CA', {
    timeZone: zone, year: 'numeric', month: '2-digit', day: '2-digit',
  }).formatToParts(now);
  return ['year', 'month', 'day'].map(type => parts.find(part => part.type === type)?.value).join('-');
}

export function calendarMonthAfter(date: string): string {
  const [year, month, day] = date.split('-').map(Number);
  const next = new Date(Date.UTC(year, month, 1));
  const lastDay = new Date(Date.UTC(year, month + 1, 0)).getUTCDate();
  next.setUTCDate(Math.min(day, lastDay));
  return next.toISOString().slice(0, 10);
}

export function nextVisit(previous: Visit | undefined, date: string): Visit | undefined {
  if (!previous) return {lastDate: date, invitationDate: null};
  if (date <= previous.lastDate) return;
  return {
    lastDate: date,
    invitationDate: previous.invitationDate ?? (date >= calendarMonthAfter(previous.lastDate) ? date : null),
  };
}

export function formatDate(date: string, locale: string): string {
  return new Intl.DateTimeFormat(locale, {dateStyle: 'medium', timeZone: 'UTC'}).format(new Date(date + 'T00:00:00Z'));
}

export function inWeightUnit(weight: Pick<Weight, 'unit' | 'value'>, unit: WeightUnit): number {
  if (weight.unit === unit) return weight.value;
  return unit === 'kg' ? weight.value * 0.45359237 : weight.value / 0.45359237;
}

export function measurementUnit(units: Units): WeightUnit {
  return units === 'metric' ? 'kg' : 'lb';
}

export function inputText(form: FormData, key: string): string {
  return String(form.get(key) ?? '').trim();
}
