import { experienceOptions, profileCopy, questionnaireCopy } from '../profile/copy';
import type { Profile, Questionnaire } from '../profile/model';
import type { Locale } from '../shell';
import type { Occurrence, Planner } from '../training/planner';
import { exchangeCategories, planDays, priorities, replyExample, type PlanRequest, type RequestClass } from './contract';
import { promptCopy } from './prompt-copy';

type CalendarOccurrence = Occurrence & { seriesId?: string | null };
type Location = { id: string; name: string; equipment: string[] };
export type PromptSnapshot = {
  revision: number;
  profile: Profile | null;
  locations: Location[];
  requests: { id: string }[];
};
export type PromptChoices = { excluded: Record<string, boolean>; classes: boolean; places: boolean; busy: boolean };

const suggestedAnswers = ['daysPerWeek', 'sessionMinutes'] as const;
const optionalAnswers = [
  'main', 'goal', 'priorities', 'equipment', 'weeklyWindows', 'restPreferences', 'clubSchedule',
  'pastActivities', 'activityContext', 'lifestyle', 'limitations',
] as const;

type Field = { key: string; value: string; suggested: boolean };
export function profileFields(profile: Profile, lang: Locale): Field[] {
  const t = profileCopy[lang];
  const fields: Field[] = [
    { key: 'units', value: t[profile.units], suggested: true },
  ];
  if (profile.trainingStatus) fields.push({ key: 'trainingStatus', value: t[profile.trainingStatus], suggested: true });
  if (profile.experience) {
    const level = experienceOptions.find(option => option === profile.experience);
    fields.push({ key: 'experience', value: level ? t[level] : profile.experience, suggested: !!level });
  }
  if (profile.currentTraining?.length) {
    fields.push({ key: 'currentTraining', value: profile.currentTraining.join(', '), suggested: false });
  }
  const answers = profile.questionnaire;
  if (!answers) return fields;
  for (const key of suggestedAnswers) {
    if (answers[key]) fields.push({ key, value: String(answers[key]), suggested: true });
  }
  for (const field of optionalAnswers) {
    const key = field === 'main' ? 'primaryActivity' : field;
    const value = answers[key]?.trim();
    if (value) fields.push({ key, value, suggested: false });
  }
  return fields;
}

export function contextLabel(key: string, lang: Locale): string {
  return promptCopy[lang].fieldNames[key as keyof typeof promptCopy.en.fieldNames]
    ?? questionnaireCopy[lang][key as keyof Questionnaire] ?? key;
}

export function createRequest(
  model: Planner, snapshot: PromptSnapshot, profile: Profile,
  id: string, start: string, language: Locale, choices: PromptChoices, end = model.shift(start, planDays - 1),
): PlanRequest {
  const context = Object.fromEntries(profileFields(profile, language)
    .filter(field => !(choices.excluded[field.key] ?? !field.suggested))
    .map(field => [field.key, field.value]));
  const bookings = (model.readOccurrences(snapshot, { start, end }) as CalendarOccurrence[])
    .filter(item => item.status === 'planned' && !item.replacement && (item.planned.placement.kind === 'week'
      ? item.planned.placement.date <= end && model.shift(item.planned.placement.date, 6) >= start
      : model.inRange(item.planned.placement.date, start, end)))
    .sort((a, b) => a.planned.placement.date.localeCompare(b.planned.placement.date) || a.id.localeCompare(b.id));
  const classes = new Map<string, RequestClass>();
  const busy: PlanRequest['busy'] = [];
  for (const item of bookings) {
    const { placement, duration } = item.planned;
    const booking = { date: placement.date < start ? start : placement.date, time: placement.kind === 'exact' ? placement.time : null, minutes: duration };
    const group = item.commitmentId ?? (item.legacy && item.planned.activity === 'club' ? item.seriesId ?? item.id : null);
    if (group !== null && choices.classes) {
      const key = (item.legacy ? 'legacy:' : 'native:') + group;
      const series = classes.get(key) ?? { alias: 'class-' + (classes.size + 1), occurrenceIds: [], bookings: [] };
      series.occurrenceIds.push(item.id);
      series.bookings.push(booking);
      classes.set(key, series);
    } else if (group === null && choices.busy) {
      busy.push(booking);
    }
  }
  const places = choices.places ? [...snapshot.locations].sort((a, b) => a.id.localeCompare(b.id))
    .map((place, index) => ({ alias: 'place-' + (index + 1), id: place.id, equipment: [...place.equipment] })) : [];
  return { id, kind: 'create', start, end, timezone: profile.timezone, language, classes: [...classes.values()], places, context, busy };
}

export function assemblePrompt(request: PlanRequest): string {
  const t = promptCopy[request.language];
  const athlete = Object.fromEntries(Object.entries(request.context).map(([key, value]) => [contextLabel(key, request.language), value]));
  const context = {
    [t.fieldNames.timezone]: request.timezone,
    [t.profile]: athlete,
    [t.classes]: request.classes.map(({ alias, bookings }) => ({ alias, bookings })),
    [t.places]: request.places.map(({ alias, equipment }) => ({ alias, equipment })),
    [t.busy]: request.busy,
  };
  return [
    t.intro,
    t.scope(request.start, request.end, request.timezone),
    t.contextLead + '\n' + JSON.stringify(context, null, 2),
    t.interview,
    t.strategy,
    t.output,
    t.schema(Object.keys(exchangeCategories).join(', '), priorities.join(', ')),
    t.example + '\n' + JSON.stringify(replyExample(request), null, 2),
  ].join('\n\n');
}
