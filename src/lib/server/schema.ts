import {date, index, integer, jsonb, pgTable, primaryKey, text, timestamp, boolean, uniqueIndex} from 'drizzle-orm/pg-core';

export const user = pgTable('user', {
  id: text().primaryKey(),
  name: text().notNull(),
  email: text().notNull().unique(),
  emailVerified: boolean('email_verified').notNull().default(false),
  image: text(),
  createdAt: timestamp('created_at', {withTimezone: true}).notNull().defaultNow(),
  updatedAt: timestamp('updated_at', {withTimezone: true}).notNull().defaultNow(),
});

export const session = pgTable('session', {
  id: text().primaryKey(),
  token: text().notNull().unique(),
  expiresAt: timestamp('expires_at', {withTimezone: true}).notNull(),
  createdAt: timestamp('created_at', {withTimezone: true}).notNull().defaultNow(),
  updatedAt: timestamp('updated_at', {withTimezone: true}).notNull().defaultNow(),
  ipAddress: text('ip_address'),
  userAgent: text('user_agent'),
  userId: text('user_id').notNull().references(() => user.id, {onDelete: 'cascade'}),
}, table => [index('session_user_idx').on(table.userId)]);

export const account = pgTable('account', {
  id: text().primaryKey(),
  accountId: text('account_id').notNull(),
  providerId: text('provider_id').notNull(),
  userId: text('user_id').notNull().references(() => user.id, {onDelete: 'cascade'}),
  accessToken: text('access_token'),
  refreshToken: text('refresh_token'),
  idToken: text('id_token'),
  accessTokenExpiresAt: timestamp('access_token_expires_at', {withTimezone: true}),
  refreshTokenExpiresAt: timestamp('refresh_token_expires_at', {withTimezone: true}),
  scope: text(),
  password: text(),
  createdAt: timestamp('created_at', {withTimezone: true}).notNull().defaultNow(),
  updatedAt: timestamp('updated_at', {withTimezone: true}).notNull().defaultNow(),
}, table => [
  index('account_user_idx').on(table.userId),
  uniqueIndex('account_provider_identity_idx').on(table.providerId, table.accountId),
]);

export const verification = pgTable('verification', {
  id: text().primaryKey(),
  identifier: text().notNull(),
  value: text().notNull(),
  expiresAt: timestamp('expires_at', {withTimezone: true}).notNull(),
  createdAt: timestamp('created_at', {withTimezone: true}).notNull().defaultNow(),
  updatedAt: timestamp('updated_at', {withTimezone: true}).notNull().defaultNow(),
}, table => [index('verification_identifier_idx').on(table.identifier)]);

export const planner = pgTable('planner', {
  userId: text('user_id').primaryKey().references(() => user.id, {onDelete: 'cascade'}),
  revision: integer().notNull(),
  writeId: text('write_id').notNull(),
  state: jsonb().notNull(),
});

export const plannerWrite = pgTable('planner_write', {
  userId: text('user_id').notNull().references(() => user.id, {onDelete: 'cascade'}),
  writeId: text('write_id').notNull(),
  revision: integer().notNull(),
}, table => [primaryKey({columns: [table.userId, table.writeId]})]);

// Opaque account-status key, with no Google identity or planner data.
export const deletedAccount = pgTable('deleted_account', {
  statusKey: text('status_key').primaryKey(),
});

export const usageCount = pgTable('usage_count', {
  day: date().notNull(),
  action: text().notNull(),
  count: integer().notNull(),
}, table => [primaryKey({columns: [table.day, table.action]})]);
