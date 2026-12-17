import {error, json} from '@sveltejs/kit';
import {eq} from 'drizzle-orm';
import {getDatabase} from '../../../../lib/server/runtime';
import {deletedAccount} from '../../../../lib/server/schema';
import type {RequestHandler} from './$types';

export const GET: RequestHandler = async ({request, setHeaders}) => {
  setHeaders({'cache-control': 'private, no-store'});
  const key = request.headers.get('x-sylar-account-status') ?? '';
  if (!/^[0-9a-f]{64}$/.test(key)) error(400, 'Expected an account status key');
  const db = getDatabase();
  if (!db) error(503, 'Accounts are unavailable');
  const [removed] = await db.select().from(deletedAccount).where(eq(deletedAccount.statusKey, key));
  return json({deleted: Boolean(removed)});
};
