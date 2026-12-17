import type { ClubOption, Occurrence, Placement, Planner, Prescription, Snapshot } from '../training/planner';
import { planRestOn } from '../plans/types';

const time = /^(?:[01]\d|2[0-3]):[0-5]\d$/;
const minutes = (value: string) => Number(value.slice(0, 2)) * 60 + Number(value.slice(3));
export const normalizedTitle = (title: string) => title.normalize().trim().toLocaleLowerCase();
export const formText = (data: FormData, key: string) => String(data.get(key) ?? '').trim();

export function getPlacement(model: Planner, data: FormData): Placement {
  const date = formText(data, 'date');
  if (!model.isDate(date)) throw new Error('invalid');
  const kind = formText(data, 'timing');
  if (kind === 'week') return { kind, date: model.monday(date) };
  if (kind === 'day') return { kind, date };
  if (kind === 'exact') {
    const value = formText(data, 'time');
    if (time.test(value)) return { kind, date, time: value };
  }
  if (kind === 'window') {
    const start = formText(data, 'start');
    const end = formText(data, 'end');
    if (time.test(start) && time.test(end) && start < end) return { kind, date, start, end };
  }
  throw new Error('invalid');
}

export function samePlacement(a: Placement, b: Placement) {
  return a.kind === b.kind && a.date === b.date
    && (a.kind !== 'exact' || (b.kind === 'exact' && a.time === b.time))
    && (a.kind !== 'window' || (b.kind === 'window' && a.start === b.start && a.end === b.end));
}

export function hasBooking(model: Planner, state: Snapshot, item: Occurrence) {
  const date = item.original.placement.date;
  return (model.readOccurrences(state, { start: date, end: date }) as Occurrence[]).some(existing =>
    existing.id === item.id || (item.commitmentId && existing.commitmentId === item.commitmentId
      && samePlacement(existing.original.placement, item.original.placement)));
}

export function updateBooking(model: Planner, state: Snapshot, id: string, changes: Partial<Occurrence>) {
  const current = model.retainOccurrence(state, id) as Occurrence | undefined;
  if (!current) throw new Error('changed');
  const next = { ...current, ...changes };
  if (current.legacy) {
    const row = state.sessions.find(item => item.id === id);
    if (!row) throw new Error('changed');
    row.status = next.status;
    row.calendar = { planned: next.planned, priority: next.priority, skipReason: next.skipReason, replacement: next.replacement };
  } else {
    state.occurrences[state.occurrences.findIndex(item => item.id === id)] = next;
  }
}

export function sameTimetable(a: ClubOption, b: ClubOption) {
  const first = a.prescription.placement.date;
  const second = b.prescription.placement.date;
  return a.commitmentId === b.commitmentId
    && (!a.end || a.end >= second) && (!b.end || b.end >= first)
    && new Date(first + 'T00:00Z').getUTCDay() === new Date(second + 'T00:00Z').getUTCDay()
    && samePlacement(a.prescription.placement, { ...b.prescription.placement, date: first });
}

function exactStart(plan: Prescription) {
  if (plan.placement.kind !== 'exact') return null;
  const wall = Date.parse(plan.placement.date + 'T' + plan.placement.time + ':00Z');
  const format = new Intl.DateTimeFormat('en', { timeZone: plan.timezone, timeZoneName: 'longOffset' });
  const offsetAt = (point: number) => {
    const zone = format.formatToParts(point).find(part => part.type === 'timeZoneName')?.value;
    return zone && zone !== 'GMT' ? (zone[3] === '-' ? -1 : 1) * minutes(zone.slice(4)) * 60000 : 0;
  };
  return wall - offsetAt(wall - offsetAt(wall));
}

export function warnings(model: Pick<Planner, 'shift' | 'readOccurrences' | 'inRange'>,
  snapshot: Snapshot, proposal: Prescription, exclude: string[], include = (_item: Occurrence) => true) {
  const { date, kind } = proposal.placement;
  if (kind === 'week') return { rest: false, overlaps: [] };
  const rest = snapshot.restDays.some(day => day.id === date) || !!planRestOn(snapshot.plans, date);
  const start = exactStart(proposal);
  if (start === null) return { rest, overlaps: [] };
  const bookings = model.readOccurrences(snapshot, { start: model.shift(date, -2), end: model.shift(date, 2) }) as Occurrence[];
  const overlaps = bookings.flatMap(item => {
    if (exclude.includes(item.id) || !include(item) || item.status !== 'planned' || item.replacement
      || !model.inRange(item.planned.placement.date, model.shift(date, -2), model.shift(date, 2))) return [];
    const other = exactStart(item.planned);
    if (other === null) return [];
    const overlap = (Math.min(start + (proposal.duration ?? 0) * 60000, other + (item.planned.duration ?? 0) * 60000)
      - Math.max(start, other)) / 60000;
    return overlap > 0 || start === other ? [{ id: item.id, title: item.planned.title, overlap }] : [];
  });
  return { rest, overlaps };
}
