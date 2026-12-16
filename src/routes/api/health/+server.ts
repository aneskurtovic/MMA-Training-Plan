import {json} from '@sveltejs/kit';
import {env} from 'node:process';
import {sql} from 'drizzle-orm';
import {getDatabase} from '../../../lib/server/runtime';

export async function GET() {
  const db = getDatabase();
  try {
    if (!db) throw new Error('Database is missing');
    await db.execute(sql`select 1 from planner limit 1`);
    return json({status: 'ok', revision: env.SYLAR_RELEASE}, {headers: {'cache-control': 'no-store'}});
  } catch {
    return json({status: 'unavailable'}, {status: 503, headers: {'cache-control': 'no-store'}});
  }
}
