import {json} from '@sveltejs/kit';
import {getAuth, googleReady} from '../../../lib/server/runtime';
import type {RequestHandler} from './$types';

export const GET: RequestHandler = async ({request, setHeaders}) => {
  setHeaders({'cache-control': 'private, no-store'});
  const session = await getAuth()?.api.getSession({headers: request.headers});
  const user = session ? {id: session.user.id, name: session.user.name} : null;
  return json({googleReady: googleReady(), user});
};
