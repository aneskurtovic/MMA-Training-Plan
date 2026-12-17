import {error} from '@sveltejs/kit';
import {sql} from 'drizzle-orm';
import {getDatabase} from '../../../lib/server/runtime';
import {usageCount} from '../../../lib/server/schema';
import type {RequestHandler} from './$types';

const actions = new Set(['landing', 'planning_open']);

export const POST: RequestHandler = async ({request, url, setHeaders}) => {
  setHeaders({'cache-control': 'no-store'});
  if (request.headers.get('origin') !== url.origin) error(403, 'Origin does not match');
  const action = await request.text();
  if (!actions.has(action)) error(400, 'Unknown action');
  const db = getDatabase();
  if (db) {
    const day = new Date().toISOString().slice(0, 10);
    await db.insert(usageCount).values({day, action, count: 1}).onConflictDoUpdate({
      target: [usageCount.day, usageCount.action],
      set: {count: sql`${usageCount.count} + 1`},
    });
  }
  return new Response(null, {status: 204});
};
