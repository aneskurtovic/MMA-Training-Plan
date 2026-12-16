import type {
  Finding, PlanRequest, Priority, ReviewBooking, ReviewCalendar,
} from '../contract';
import type { Occurrence, Prescription } from '../../training/planner';

function isClass(occurrence: Occurrence) {
  return Boolean(occurrence.commitmentId || (occurrence.legacy && occurrence.planned.activity === 'club'));
}

function toBooking(occurrence: Occurrence): ReviewBooking {
  return {
    id: occurrence.id, source: isClass(occurrence) ? 'class' : 'existing',
    planned: occurrence.planned,
    priority: (occurrence as Occurrence & {priority?: Priority}).priority ?? null,
  };
}

function inRange(date: string, request: PlanRequest) {
  return date >= request.start && date <= request.end;
}

export function calendarBookings(calendar: ReviewCalendar, request: PlanRequest) {
  const linkedIds = new Set(calendar.logs.flatMap(log =>
    log.sessionId && log.outcome !== 'skipped' && log.outcome !== 'missed' ? [log.sessionId] : []));
  const entries = new Map<string, ReviewBooking>();
  for (const occurrence of calendar.occurrences) {
    const included = (occurrence.status === 'planned' && !occurrence.replacement) || linkedIds.has(occurrence.id);
    if (included && inRange(occurrence.planned.placement.date, request)) {
      entries.set(occurrence.id, toBooking(occurrence));
    }
  }
  return [...entries.values()];
}

function bookingOrder(a: ReviewBooking, b: ReviewBooking) {
  const left = a.planned.placement;
  const right = b.planned.placement;
  return left.date.localeCompare(right.date)
    || (left.kind === 'exact' ? left.time : '24:00').localeCompare(right.kind === 'exact' ? right.time : '24:00')
    || a.id.localeCompare(b.id);
}

function minuteBounds(booking: ReviewBooking, formatters: Map<string, Intl.DateTimeFormat>) {
  const {placement, duration, timezone} = booking.planned;
  if (placement.kind !== 'exact' || duration === null) return null;
  let parts = formatters.get(timezone);
  if (!parts) {
    parts = new Intl.DateTimeFormat('en', {timeZone: timezone, timeZoneName: 'longOffset'});
    formatters.set(timezone, parts);
  }
  const wall = Date.parse(placement.date + 'T' + placement.time + ':00Z');
  const offsetAt = (point: number) => {
    const zone = parts.formatToParts(point).find(part => part.type === 'timeZoneName')?.value;
    if (!zone || zone === 'GMT') return 0;
    const [hours, minutes] = zone.slice(4).split(':').map(Number);
    return (zone[3] === '-' ? -1 : 1) * (hours * 60 + minutes) * 60000;
  };
  const first = wall - offsetAt(wall);
  const start = wall - offsetAt(first);
  return {start, end: start + duration * 60000};
}

function label(booking: ReviewBooking) {
  const {title, placement, duration} = booking.planned;
  const at = placement.kind === 'exact' ? placement.time : '';
  return [title, placement.date, at, duration === null ? '' : duration + ' min'].filter(Boolean).join(' · ');
}

function similar(a: Prescription, b: Prescription) {
  return a.placement.date === b.placement.date
    && a.title.normalize().trim().toLowerCase() === b.title.normalize().trim().toLowerCase()
    && (a.placement.kind !== 'exact' || b.placement.kind !== 'exact' || a.placement.time === b.placement.time);
}

function clashFindings(proposed: ReviewBooking[], existing: ReviewBooking[], calendar: ReviewCalendar, request: PlanRequest) {
  const nearbyStart = new Date(request.start + 'T00:00:00Z');
  const nearbyEnd = new Date(request.end + 'T00:00:00Z');
  nearbyStart.setUTCDate(nearbyStart.getUTCDate() - 2);
  nearbyEnd.setUTCDate(nearbyEnd.getUTCDate() + 2);
  const first = nearbyStart.toISOString().slice(0, 10);
  const last = nearbyEnd.toISOString().slice(0, 10);
  const adjacent = calendar.occurrences.filter(occurrence => {
    const {date} = occurrence.planned.placement;
    return occurrence.status === 'planned' && date >= first && date <= last && !inRange(date, request);
  }).map(toBooking);
  const all = [...existing, ...adjacent, ...proposed];
  const formatters = new Map<string, Intl.DateTimeFormat>();
  const bounds = all.map(booking => minuteBounds(booking, formatters));
  const findings: Finding[] = [];
  for (let i = existing.length + adjacent.length; i < all.length; i++) {
    for (let j = 0; j < i; j++) {
      const a = all[i];
      const b = all[j];
      const left = bounds[i];
      const right = bounds[j];
      const overlaps = left && right && left.start < right.end && right.start < left.end;
      const duplicate = similar(a.planned, b.planned);
      if (!overlaps && !duplicate) continue;
      const code = duplicate ? 'similar' : 'overlap';
      findings.push({severity: 'warning', code, path: 'plan.schedule', values: [label(a), label(b)]});
      if (findings.length === 24) {
        findings.push({severity: 'warning', code: 'overlapLimit', path: 'plan.schedule'});
        return findings;
      }
    }
  }
  return findings;
}

export function calendarFindings(
  proposed: ReviewBooking[], existing: ReviewBooking[], selected: Set<string>,
  calendar: ReviewCalendar, request: PlanRequest,
) {
  const findings = clashFindings(proposed, existing, calendar, request);
  const bookings = [...existing, ...proposed].sort(bookingOrder);
  const classCount = existing.filter(booking => booking.source === 'class').length;
  if (classCount) {
    findings.push({ severity: 'info', code: 'classesKept', path: 'plan.commitments', values: [String(classCount)] });
  }
  const classes = new Map(existing.filter(booking => booking.source === 'class').map(item => [item.id, item]));
  for (const item of request.classes) {
    if (!selected.has(item.alias)) continue;
    const live = [...new Set(item.occurrenceIds)].flatMap(id => {
      const booking = classes.get(id)?.planned;
      if (!booking) return [];
      return [{
        date: booking.placement.date,
        time: booking.placement.kind === 'exact' ? booking.placement.time : null,
        minutes: booking.duration,
      }];
    });
    const slots = (bookings: PlanRequest['classes'][number]['bookings']) =>
      bookings.map(({date, time, minutes}) => JSON.stringify([date, time, minutes])).sort().join('\n');
    if (slots(live) !== slots(item.bookings)) {
      findings.push({ severity: 'warning', code: 'classChanged', path: 'plan.commitments', values: [item.alias] });
    }
  }
  return {bookings, findings};
}
