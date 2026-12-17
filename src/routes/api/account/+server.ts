import {error, json} from '@sveltejs/kit';
import {and, eq, gt} from 'drizzle-orm';
import {getAuth, getDatabase, googleReady} from '../../../lib/server/runtime';
import {accountPath, accountStatusKey, challengeCookie, consentCookie, readProof} from '../../../lib/server/account-proof';
import {deletedAccount, session, user} from '../../../lib/server/schema';
import type {RequestHandler} from './$types';

export const GET: RequestHandler = async ({request, cookies, setHeaders}) => {
  setHeaders({'cache-control': 'private, no-store'});
  const current = await getAuth()?.api.getSession({headers: request.headers});
  if (!current) return json({googleReady: googleReady(), user: null});
  const proof = readProof(consentCookie, cookies.get(consentCookie));
  return json({
    googleReady: googleReady(),
    user: {id: current.user.id, name: current.user.name},
    statusKey: accountStatusKey(current.user.id),
    deletionReady: proof?.userId === current.user.id && proof.sessionId === current.session.id,
  });
};

export const DELETE: RequestHandler = async ({request, cookies, url, setHeaders}) => {
  setHeaders({'cache-control': 'private, no-store'});
  if (request.headers.get('origin') !== url.origin) error(403, 'Origin does not match');
  const auth = getAuth();
  const db = getDatabase();
  if (!auth || !db) error(503, 'Accounts are unavailable');
  const current = await auth.api.getSession({headers: request.headers});
  if (!current || request.headers.get('x-sylar-account') !== current.user.id) error(401, 'Sign in first');
  const proof = readProof(consentCookie, cookies.get(consentCookie));
  if (proof?.userId !== current.user.id || proof.sessionId !== current.session.id) error(403, 'Confirm with Google first');

  await db.transaction(async tx => {
    const [owner] = await tx.select({id: user.id}).from(user).where(eq(user.id, current.user.id)).for('update');
    if (!owner) error(401, 'Sign in first');
    const [active] = await tx.select({id: session.id}).from(session).where(and(
      eq(session.id, current.session.id), eq(session.userId, owner.id), gt(session.expiresAt, new Date()),
    ));
    if (!active) error(401, 'Sign in first');
    await tx.insert(deletedAccount).values({statusKey: accountStatusKey(owner.id)}).onConflictDoNothing();
    await tx.delete(user).where(eq(user.id, owner.id));
  });
  cookies.delete(challengeCookie, {path: accountPath});
  cookies.delete(consentCookie, {path: accountPath});
  const {authCookies} = await auth.$context;
  for (const cookie of Object.values(authCookies)) {
    cookies.delete(cookie.name, {path: cookie.attributes.path ?? '/', secure: cookie.attributes.secure});
  }
  return new Response(null, {status: 204});
};
