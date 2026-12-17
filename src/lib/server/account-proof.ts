import {createHmac, timingSafeEqual} from 'node:crypto';
import {env} from 'node:process';

export const challengeCookie = 'sylar-deletion-challenge';
export const consentCookie = 'sylar-deletion-consent';
export const proofLifetime = 10 * 60;
export const accountPath = '/api/account';

export type AccountProof = {
  userId: string;
  sessionId: string;
  nonce: string;
  issued: number;
};

function digest(namespace: string, value: string) {
  const secret = env.BETTER_AUTH_SECRET;
  if (!secret || secret.length < 32) throw new Error('Accounts are unavailable');
  return createHmac('sha256', secret).update(namespace).update(':').update(value).digest('hex');
}

export function accountStatusKey(userId: string) {
  return digest('account-status', userId);
}

export function sealProof(purpose: string, data: AccountProof) {
  const body = Buffer.from(JSON.stringify(data)).toString('base64url');
  return body + '.' + digest(purpose, body);
}

export function readProof(purpose: string, value?: string): AccountProof | null {
  if (!value || value.length > 2048) return null;
  const [body, signature, extra] = value.split('.');
  if (!body || !signature || extra !== undefined || !/^[0-9a-f]{64}$/.test(signature)) return null;
  if (!timingSafeEqual(Buffer.from(signature, 'hex'), Buffer.from(digest(purpose, body), 'hex'))) return null;
  try {
    const data = JSON.parse(Buffer.from(body, 'base64url').toString('utf8')) as AccountProof;
    return Date.now() < data.issued + proofLifetime * 1000 ? data : null;
  } catch {
    return null;
  }
}
