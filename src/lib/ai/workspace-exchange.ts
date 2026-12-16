
import { draftFormat, draftVersion } from './contract';
import { decode, fail, integer, key, list, shape } from './reader';
import { orderedJSON } from '../../../planner/serialization.js';
import { exchangeKind, type ExchangeDocument, type PartialReply, type WorkspaceRequest } from './workspace-types';

const headers = ['format', 'version', 'kind', 'request', 'part', 'plan', 'changes', 'suggestions'];
const collections = ['weeks', 'phases', 'commitments', 'workouts', 'schedule', 'variations', 'weeklyTargets', 'restDates'];

export function exchangeHeader(value: unknown) {
  const row = shape(value, '$', headers);
  if (row.format !== draftFormat || row.version !== draftVersion) fail('format', '$');
  if (row.kind !== 'create' && row.kind !== 'revise') fail('kind', 'kind');
  if (row.request !== undefined && (typeof row.request !== 'string' || row.request.length > 128)) fail('request', 'request');
  return row as ExchangeDocument & {kind: 'create' | 'revise'; request?: string};
}

export function readExchange(input: string, requests: WorkspaceRequest[]) {
  const row = exchangeHeader(decode(input));
  const request = row.request === undefined ? undefined : requests.find(item => item.id === row.request);
  if (!request && (row.request !== undefined || row.kind === 'revise')) fail('unknownRequest', 'request');
  if (request && row.kind !== exchangeKind(request.scope.intent)) fail('kind', 'kind');
  if (row.part === undefined) return {document: row, request};
  const part = shape(row.part, 'part', ['group', 'number', 'total']);
  const group = key(part.group, 'part.group');
  const total = integer(part.total, 'part.total', 2, 24);
  const number = integer(part.number, 'part.number', 1, total);
  const {part: _, ...document} = row;
  return {document, request, part: {group, total, number, kind: row.kind}};
}

export function stagePart(input: ReturnType<typeof readExchange>, current?: PartialReply, replace = false) {
  const part = input.part!;
  if (current && (current.group !== part.group || current.total !== part.total || current.kind !== part.kind)) {
    fail('partMismatch', 'part');
  }
  const old = current?.parts[part.number];
  const duplicate = !!old && orderedJSON(old) === orderedJSON(input.document);
  if (old && !duplicate && !replace) return {conflict: old};
  const parts = {...current?.parts, [part.number]: input.document};
  if (JSON.stringify(parts).length > 240_000) fail('size', '$');
  return {stage: {group: part.group, total: part.total, kind: part.kind, parts}, duplicate};
}

export function assembleParts(stage: PartialReply): ExchangeDocument | undefined {
  const rows = Array.from({length: stage.total}, (_, index) => stage.parts[index + 1]);
  if (rows.some(row => !row)) return;
  const {format, version, request, kind} = exchangeHeader(rows[0]);
  const document: ExchangeDocument = {format, version, kind, ...(request === undefined ? {} : {request})};
  const plan: ExchangeDocument = {};
  let hasPlan = false;
  for (const [index, row] of rows.entries()) {
    const header = exchangeHeader(row);
    const path = 'part.' + (index + 1);
    if (header.request !== request || header.kind !== kind) fail('partMismatch', path);
    for (const field of ['changes', 'suggestions']) {
      if (row[field] === undefined) continue;
      document[field] = [...(document[field] as unknown[] ?? []), ...list(row[field], path + '.' + field, 600)];
    }
    if (row.plan === undefined) continue;
    hasPlan = true;
    const fields = shape(row.plan, path + '.plan', [
      'title', 'goal', 'start', 'end', 'handbook', 'competition', ...collections,
    ]);
    for (const [key, value] of Object.entries(fields)) {
      if (collections.includes(key)) {
        plan[key] = [...(plan[key] as unknown[] ?? []), ...list(value, path + '.plan.' + key, 600)];
      } else {
        if (Object.hasOwn(plan, key)) fail('partConflict', path + '.plan.' + key);
        plan[key] = value;
      }
    }
  }
  if (hasPlan) document.plan = plan;
  return document;
}
