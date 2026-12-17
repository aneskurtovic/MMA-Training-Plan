import {error, json} from '@sveltejs/kit';
import {and, eq, sql} from 'drizzle-orm';
import {getAuth, getDatabase} from '../../../lib/server/runtime';
import {planner, plannerWrite, user} from '../../../lib/server/schema';
import * as model from '../../../../planner/model.js';
import {accountStateVersion, validatePlannerData} from '../../../../planner/model.js';
import {isPlanRequest, reviewPlan, type PlanningSnapshot, type SavedPlan} from '../../../lib/ai/activation';
import {localDate, type Occurrence, type Snapshot} from '../../../lib/training/planner';
import {previewTransition, queueWarnings, readTransition} from '../../../lib/plans/lifecycle';
import {orderedJSON} from '../../../../planner/serialization.js';
import {reviewWorkspace} from '../../../lib/ai/workspace-review';
import type {WorkspaceSnapshot} from '../../../lib/ai/workspace-request';
import {requiresHandoff, workspaceDraft, workspaceRequest} from '../../../lib/ai/workspace-types';
import type {RequestEvent, RequestHandler} from './$types';

async function account(event: RequestEvent) {
  event.setHeaders({'cache-control': 'private, no-store'});
  const db = getDatabase();
  const auth = getAuth();
  if (!auth || !db) error(503, 'Accounts are unavailable');
  const session = await auth.api.getSession({headers: event.request.headers});
  if (!session) error(401, 'Sign in first');
  if (event.request.headers.get('x-sylar-account') !== session.user.id) error(401, 'Account changed');
  return {db, userId: session.user.id};
}

async function snapshot(db: NonNullable<ReturnType<typeof getDatabase>>, userId: string) {
  const [row] = await db.select().from(planner).where(eq(planner.userId, userId));
  return row ? {revision: row.revision, state: row.state, writeId: row.writeId} : {revision: 0, state: null, writeId: null};
}

function supportsAccountState(request: Request) {
  return request.headers.get('x-sylar-planner-version') === String(accountStateVersion);
}

function readableSnapshot(live: Awaited<ReturnType<typeof snapshot>>, request: Request) {
  if (live.revision === 0) return live;
  const version = (live.state as {version?: number} | null)?.version;
  if (version !== 1 && !((version === 2 || version === accountStateVersion) && supportsAccountState(request))) {
    error(406, 'Planner version unavailable');
  }
  return live;
}

export const GET: RequestHandler = async event => {
  const {db, userId} = await account(event);
  return json(readableSnapshot(await snapshot(db, userId), event.request));
};

export const POST: RequestHandler = async event => {
  if (event.request.headers.get('origin') !== event.url.origin) error(403, 'Origin does not match');
  const {db, userId} = await account(event);
  if (!supportsAccountState(event.request)) error(406, 'Planner version unavailable');
  if (event.request.headers.get('content-type')?.split(';')[0] !== 'application/json') error(415, 'Expected JSON');

  const body = await event.request.json().catch(() => null);
  if (body?.transition !== undefined) {
    const command = readTransition(body.transition);
    if (!command || !Number.isInteger(body.revision) || body.revision < 1 || body.revision >= 2147483647
      || !Array.isArray(body.accepted) || !body.accepted.every((key: unknown) => typeof key === 'string')) error(400, 'Invalid transition');
    const live = await snapshot(db, userId);
    if (live.revision !== body.revision) return json({code: 'stale'}, {status: 409});
    const current = model.upgradePlannerData(live.state) as unknown as Snapshot;
    const today = localDate(current.profile?.timezone ?? 'UTC');
    if (body.reviewedDate !== undefined && body.reviewedDate !== today) return json({code: 'stale'}, {status: 409});
    let state;
    try {
      if (command.kind === 'publish' && !current.plans.some(row => row.id === command.draftId)) {
        const draft = current.drafts.find(row => row.id === command.draftId);
        if (draft && workspaceDraft(draft) && draft.proposal.appliedPlanId === undefined) {
          const accountState = current as WorkspaceSnapshot;
          const request = accountState.requests.filter(workspaceRequest).find(row => row.id === draft.requestId);
          const checked = reviewWorkspace(model, accountState, draft, request, draft.proposal.language);
          if (!checked.selection || Boolean(command.application) !== requiresHandoff(checked.selection)
            || orderedJSON(checked.selection) !== orderedJSON(draft.proposal.approved)) {
            return json({code: 'stale'}, {status: 409});
          }
        }
      }
      const result = previewTransition(model, current, command, today, model.uid);
      if (result.next === current) return json({unchanged: true});
      if (result.blocked?.length) return json({code: 'invalid'}, {status: 422});
      if (command.kind !== 'advance' && result.findings.some(row => !body.accepted.includes(row.key))) {
        return json({code: 'stale'}, {status: 409});
      }
      state = validatePlannerData(result.next);
    } catch {
      return json({code: 'invalid'}, {status: 422});
    }
    const revision = live.revision + 1;
    const rows = await db.update(planner).set({state, revision, writeId: model.uid()})
      .where(and(eq(planner.userId, userId), eq(planner.revision, live.revision))).returning({revision: planner.revision});
    return rows.length ? json({state, revision}) : json({code: 'stale'}, {status: 409});
  }
  if (!Number.isInteger(body?.revision) || body.revision < 1 || body.revision >= 2147483647
    || typeof body.requestId !== 'string' || !/^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i.test(body.requestId)) {
    error(400, 'Invalid approval');
  }

  function alreadyApproved(live: Awaited<ReturnType<typeof snapshot>>) {
    const state = live.state as PlanningSnapshot | null;
    const plan = state?.plans?.find(item => item.requestId === body.requestId);
    if (!plan) return null;
    const canAccept = live.revision === body.revision + 1 && plan.approvedRevision === live.revision;
    return json({planId: plan.id, revision: live.revision, ...(canAccept ? {state: live.state} : {})});
  }

  const live = await snapshot(db, userId);
  const replay = alreadyApproved(live);
  if (replay) return replay;
  if (live.revision !== body.revision) return json({code: 'stale'}, {status: 409});
  const liveVersion = (live.state as {version?: number} | null)?.version;
  if (liveVersion !== 2 && liveVersion !== accountStateVersion) error(406, 'Planner version unavailable');
  const current = model.upgradePlannerData(live.state) as unknown as PlanningSnapshot & Snapshot & {version: number};
  const request = current.requests.filter(isPlanRequest).find(row => row.id === body.requestId);
  const draft = current.drafts.find(row => row.id === body.requestId && row.requestId === body.requestId);
  if (!request || !draft) error(422, 'No reviewed draft for this request');
  const {proposal, findings} = reviewPlan(model, current, request, JSON.stringify(draft.proposal));
  if (!proposal || findings.some(finding => finding.severity === 'error')) error(422, 'Draft requires a new review');

  const {bookings, ...details} = proposal;
  const revision = live.revision + 1;
  const id = model.uid();
  const status = proposal.start <= localDate(request.timezone) ? 'active' : 'upcoming';
  const plan: SavedPlan = {...details, id, status, requestId: request.id, approvedRevision: revision,
    classOccurrenceIds: bookings.filter(row => row.source === 'class').map(row => row.id)};
  const plans = current.plans.map((row): SavedPlan => status === 'active' && row.status === 'active' && row.end < plan.start
    ? {...row, status: 'archived', ended: {effective: model.shift(row.end, 1), reason: 'completed'}} : row);
  const additions = bookings.filter(row => row.source === 'proposed').map((row): Occurrence => ({
    id: model.uid(), planId: id, commitmentId: null, status: 'planned', priority: row.priority ?? undefined,
    original: row.planned, planned: row.planned,
  }));
  for (const classId of plan.classOccurrenceIds ?? []) model.retainOccurrence(current, classId);
  const proposed = {...current, plans: [...plans, plan], occurrences: [...current.occurrences, ...additions]};
  if (status === 'upcoming') plan.queued = { warnings: queueWarnings(model, proposed, plan).map(row => row.key) };
  const state = validatePlannerData(proposed);
  const rows = await db.update(planner).set({state, revision, writeId: model.uid()})
    .where(and(eq(planner.userId, userId), eq(planner.revision, live.revision))).returning({revision: planner.revision});
  if (rows.length) return json({planId: id, revision, state});
  return alreadyApproved(await snapshot(db, userId)) ?? json({code: 'stale'}, {status: 409});
};

export const PUT: RequestHandler = async event => {
  if (event.request.headers.get('origin') !== event.url.origin) error(403, 'Origin does not match');
  const {db, userId} = await account(event);
  if (event.request.headers.get('content-type')?.split(';')[0] !== 'application/json') error(415, 'Expected JSON');

  const body = await event.request.json().catch(() => null);
  if (!Number.isInteger(body?.revision) || body.revision < 0 || body.revision >= 2147483647
    || typeof body.writeId !== 'string' || !/^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i.test(body.writeId)) {
    error(400, 'Invalid revision');
  }
  let state;
  try {
    state = validatePlannerData(body.state);
  } catch {
    error(400, 'Invalid planner data');
  }
  if (state.version === 2 || (state.version === accountStateVersion && !supportsAccountState(event.request))) {
    error(406, 'Planner version unavailable');
  }
  // The shared projection excludes local metadata. A cached v1 writer cannot replace an upgraded row.
  const values = {state, writeId: body.writeId};
  const compatibleVersion = state.version === 1
    ? sql`${planner.state}->>'version' = '1'`
    : sql`${planner.state}->>'version' IN ('1', '2', ${String(accountStateVersion)})`;
  const saved = await db.transaction(async tx => {
    // Serialize writes with account removal and retries on other devices.
    const [owner] = await tx.select({id: user.id}).from(user).where(eq(user.id, userId)).for('update');
    if (!owner) error(401, 'Sign in first');
    const [receipt] = await tx.select({revision: plannerWrite.revision, writeId: plannerWrite.writeId}).from(plannerWrite)
      .where(and(eq(plannerWrite.userId, userId), eq(plannerWrite.writeId, values.writeId)));
    if (receipt) return receipt.revision === body.revision + 1 ? receipt : undefined;
    const [row] = body.revision === 0
      ? await tx.insert(planner).values({...values, userId, revision: 1}).onConflictDoNothing().returning()
      : await tx.update(planner).set({...values, revision: sql`${planner.revision} + 1`})
        .where(and(eq(planner.userId, userId), eq(planner.revision, body.revision), compatibleVersion)).returning();
    if (!row) return;
    await tx.insert(plannerWrite).values({userId, writeId: row.writeId, revision: row.revision});
    return {revision: row.revision, writeId: row.writeId};
  });
  if (saved) return json(saved);

  const live = await snapshot(db, userId);
  if (live.writeId === body.writeId && live.revision === body.revision + 1) {
    return json({revision: live.revision, writeId: live.writeId});
  }
  return json(readableSnapshot(live, event.request), {status: 409});
};
