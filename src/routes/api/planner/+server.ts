import {error, json} from '@sveltejs/kit';
import {and, eq, sql} from 'drizzle-orm';
import {getAuth, getDatabase} from '../../../lib/server/runtime';
import {planner} from '../../../lib/server/schema';
import {validateBackup} from '../../../../planner/model.js';
import type {RequestEvent, RequestHandler} from './$types';

async function account(event: RequestEvent) {
  event.setHeaders({'cache-control': 'private, no-store'});
  const db = getDatabase();
  const auth = getAuth();
  if (!auth || !db) error(503, 'Accounts are unavailable');
  const session = await auth.api.getSession({headers: event.request.headers});
  if (!session) error(401, 'Sign in first');
  if (event.request.headers.get('x-sylar-account') !== session.user.id) error(401, 'Account changed');
  return {db, userId: session.user.id};
}

async function snapshot(db: NonNullable<ReturnType<typeof getDatabase>>, userId: string) {
  const [row] = await db.select().from(planner).where(eq(planner.userId, userId));
  return row ? {revision: row.revision, state: row.state, writeId: row.writeId} : {revision: 0, state: null, writeId: null};
}

export const GET: RequestHandler = async event => {
  const {db, userId} = await account(event);
  return json(await snapshot(db, userId));
};

export const PUT: RequestHandler = async event => {
  if (event.request.headers.get('origin') !== event.url.origin) error(403, 'Origin does not match');
  const {db, userId} = await account(event);
  if (event.request.headers.get('content-type')?.split(';')[0] !== 'application/json') error(415, 'Expected JSON');

  const body = await event.request.json().catch(() => null);
  if (!Number.isInteger(body?.revision) || body.revision < 0 || body.revision >= 2147483647
    || typeof body.writeId !== 'string' || !/^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i.test(body.writeId)) {
    error(400, 'Invalid revision');
  }
  let state;
  try {
    state = validateBackup({format: 'sylar-mma-backup', version: 1, data: body.state});
  } catch {
    error(400, 'Invalid planner data');
  }
  // Store only planner fields. Session and sync metadata never come from the client payload.
  const {version, periods, locations, series, sessions, logs, applied} = state;
  const values = {state: {version, periods, locations, series, sessions, logs, applied}, writeId: body.writeId};
  const rows = body.revision === 0
    ? await db.insert(planner).values({...values, userId, revision: 1}).onConflictDoNothing().returning()
    : await db.update(planner).set({...values, revision: sql`${planner.revision} + 1`})
      .where(and(eq(planner.userId, userId), eq(planner.revision, body.revision))).returning();
  if (rows[0]) return json({revision: rows[0].revision, writeId: rows[0].writeId});

  const live = await snapshot(db, userId);
  if (live.writeId === body.writeId && live.revision === body.revision + 1) {
    return json({revision: live.revision, writeId: live.writeId});
  }
  return json(live, {status: 409});
};
