import {error} from '@sveltejs/kit';
import {getAuth} from '../../../../lib/server/runtime';
import type {RequestHandler} from './$types';

const handle: RequestHandler = ({request}) => {
  const auth = getAuth();
  if (!auth) error(503, 'Accounts are unavailable');
  return auth.handler(request);
};

export const GET = handle;
export const POST = handle;
