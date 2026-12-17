import {env} from 'node:process';
import {betterAuth} from 'better-auth';
import {drizzleAdapter} from 'better-auth/adapters/drizzle';
import {drizzle} from 'drizzle-orm/node-postgres';
import pg from 'pg';
import * as schema from './schema';

function makeDatabase(connectionString: string) {
  const pool = new pg.Pool({connectionString, max: 5, connectionTimeoutMillis: 5000});
  pool.on('error', () => console.error('Idle PostgreSQL connection failed'));
  return drizzle(pool, {schema});
}

function makeAuth(db: Database, baseURL: string, secret: string) {
  return betterAuth({
    baseURL,
    secret,
    database: drizzleAdapter(db, {provider: 'pg', schema}),
    logger: {level: 'error', log: () => console.error('Authentication request failed')},
    onAPIError: {onError: () => console.error('Authentication API error')},
    account: {encryptOAuthTokens: true},
    socialProviders: env.GOOGLE_CLIENT_ID && env.GOOGLE_CLIENT_SECRET ? {
      google: {
        clientId: env.GOOGLE_CLIENT_ID, clientSecret: env.GOOGLE_CLIENT_SECRET,
        prompt: 'select_account', disableImplicitSignUp: true,
      },
    } : {},
  });
}

type Database = ReturnType<typeof makeDatabase>;
let database: Database | undefined;
let auth: ReturnType<typeof makeAuth> | undefined;

export function getDatabase() {
  return env.DATABASE_URL ? (database ??= makeDatabase(env.DATABASE_URL)) : null;
}

export function getAuth() {
  const db = getDatabase();
  const baseURL = env.ORIGIN;
  const secret = env.BETTER_AUTH_SECRET;
  if (!db || !baseURL || !secret || secret.length < 32) return null;
  return auth ??= makeAuth(db, baseURL, secret);
}

export function googleReady() {
  return Boolean(getAuth() && env.GOOGLE_CLIENT_ID && env.GOOGLE_CLIENT_SECRET);
}
