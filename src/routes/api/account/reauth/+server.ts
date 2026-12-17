import {randomUUID} from 'node:crypto';
import {error, json, redirect} from '@sveltejs/kit';
import {getAuth, googleReady} from '../../../../lib/server/runtime';
import {
  accountPath, challengeCookie, consentCookie, proofLifetime, readProof, sealProof,
} from '../../../../lib/server/account-proof';
import type {RequestHandler} from './$types';

export const POST: RequestHandler = async ({cookies, request, url, setHeaders}) => {
  setHeaders({'cache-control': 'private, no-store'});
  if (request.headers.get('origin') !== url.origin) error(403, 'Origin does not match');
  const auth = getAuth();
  if (!auth || !googleReady()) error(503, 'Google sign-in is unavailable');
  const current = await auth.api.getSession({headers: request.headers});
  if (!current || request.headers.get('x-sylar-account') !== current.user.id) error(401, 'Sign in first');

  const challenge = {userId: current.user.id, sessionId: current.session.id, nonce: randomUUID(), issued: Date.now()};
  const completion = new URL(accountPath + '/reauth', url.origin);
  completion.searchParams.set('challenge', challenge.nonce);
  const failure = new URL('/?delete=retry#profile', url.origin);
  const {headers, response} = await auth.api.signInSocial({
    headers: request.headers,
    body: {provider: 'google', disableRedirect: true, requestSignUp: false,
      callbackURL: completion.href, errorCallbackURL: failure.href},
    returnHeaders: true,
  });
  if (!response.url) error(503, 'Google sign-in is unavailable');
  const google = new URL(response.url);
  google.searchParams.set('prompt', 'consent select_account');
  cookies.delete(consentCookie, {path: accountPath});
  cookies.set(challengeCookie, sealProof(challengeCookie, challenge), {
    path: accountPath, httpOnly: true, secure: url.protocol === 'https:', sameSite: 'lax', maxAge: proofLifetime,
  });
  const outgoing = new Headers();
  for (const cookie of headers?.getSetCookie() ?? []) outgoing.append('set-cookie', cookie);
  return json({url: google.href}, {headers: outgoing});
};

export const GET: RequestHandler = async ({cookies, request, url, setHeaders}) => {
  setHeaders({'cache-control': 'private, no-store'});
  const challenge = readProof(challengeCookie, cookies.get(challengeCookie));
  const auth = getAuth();
  const current = await auth?.api.getSession({headers: request.headers});
  cookies.delete(challengeCookie, {path: accountPath});
  if (!challenge || challenge.nonce !== url.searchParams.get('challenge') || !current
    || current.user.id !== challenge.userId || current.session.id === challenge.sessionId
    || current.session.createdAt.getTime() < challenge.issued) redirect(303, '/?delete=retry#profile');

  cookies.set(consentCookie, sealProof(consentCookie, {...challenge, sessionId: current.session.id}), {
    path: accountPath, httpOnly: true, secure: url.protocol === 'https:', sameSite: 'strict', maxAge: proofLifetime,
  });
  redirect(303, '/?delete=review#profile');
};

export const DELETE: RequestHandler = async ({cookies, request, url, setHeaders}) => {
  setHeaders({'cache-control': 'private, no-store'});
  if (request.headers.get('origin') !== url.origin) error(403, 'Origin does not match');
  cookies.delete(challengeCookie, {path: accountPath});
  cookies.delete(consentCookie, {path: accountPath});
  return new Response(null, {status: 204});
};
