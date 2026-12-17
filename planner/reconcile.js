import {orderedJSON} from './serialization.js';

const same = (left, right) => orderedJSON(left) === orderedJSON(right);
const object = value => value && typeof value === 'object' && !Array.isArray(value);
const keys = (...values) => [...new Set(values.flatMap(value => Object.keys(value ?? {})))];
const rowKey = (row, key) => key === 'trainingLog' && row
  ? row.sessionId ? 'session:' + row.sessionId : 'log:' + row.id
  : row?.[key];

function collectionKey(path, ...lists) {
  const candidates = path.length === 1 && path[0] === 'logs' ? ['trainingLog'] : ['id', 'stepId', 'index'];
  return candidates.find(key => lists.every(list => list.every(row =>
    typeof rowKey(row, key) === 'string' || typeof rowKey(row, key) === 'number')
    && new Set(list.map(row => rowKey(row, key))).size === list.length));
}

function combine(base, local, remote, path, conflicts, known) {
  if (same(local, remote) || (known && same(base, local))) return remote;
  if (known && same(base, remote)) return local;

  const competingCompletions = object(local) && object(remote) && path.at(-1)?.key === 'trainingLog'
    && local.id !== remote.id;
  if (!competingCompletions && object(local) && object(remote) && (base === undefined || object(base))) {
    return Object.fromEntries(keys(base, local, remote).flatMap(key => {
      const value = combine(base?.[key], local[key], remote[key], [...path, key], conflicts, known);
      return value === undefined ? [] : [[key, value]];
    }));
  }
  if (Array.isArray(local) && Array.isArray(remote) && (base === undefined || Array.isArray(base))) {
    const key = collectionKey(path, local, remote, base ?? []);
    if (key) {
      const [before, mine, theirs] = [base ?? [], local, remote].map(rows => new Map(rows.map(row => [rowKey(row, key), row])));
      return [...new Set([...theirs.keys(), ...mine.keys()])].flatMap(id => {
        const value = combine(before.get(id), mine.get(id), theirs.get(id), [...path, {key, id}], conflicts, known);
        return value === undefined ? [] : [value];
      });
    }
  }

  conflicts.push({path, local, remote});
  return remote;
}

function recordAt(value, part) {
  if (typeof part === 'string') return value && Object.hasOwn(value, part) ? value[part] : undefined;
  return Array.isArray(value) ? value.find(row => rowKey(row, part.key) === part.id) : undefined;
}

function at(state, path) {
  return path.reduce(recordAt, state);
}

function replace(value, path, next) {
  if (!path.length) return next;
  const [part, ...rest] = path;
  const previous = recordAt(value, part);
  if (value === undefined) throw new Error('The parent record changed');
  const item = replace(previous, rest, next);
  if (typeof part === 'string') {
    const result = {...value};
    if (item === undefined) delete result[part];
    else result[part] = item;
    return result;
  }
  if (!Array.isArray(value)) throw new Error('The parent collection changed');
  if (previous === undefined) return item === undefined ? value : [...value, item];
  return value.flatMap(row => row === previous ? item === undefined ? [] : [item] : [row]);
}

function differences(before, after, path = []) {
  if (same(before, after)) return [];
  if (object(before) && object(after)) {
    return keys(before, after).flatMap(key => differences(before[key], after[key], [...path, key]));
  }
  if (Array.isArray(before) && Array.isArray(after)) {
    const key = collectionKey(path, before, after);
    if (key) {
      const rows = [...new Set([...before, ...after].map(row => rowKey(row, key)))];
      return rows.flatMap(id => {
        const part = {key, id};
        return differences(recordAt(before, part), recordAt(after, part), [...path, part]);
      });
    }
  }
  return [{path, local: after, remote: before}];
}

function conflictId(changes) {
  return JSON.stringify(changes.map(change => change.path));
}

export function reconcile(base, local, remote, validate, deferred = []) {
  const changes = [];
  let state = combine(base, local, remote, [], changes, base !== undefined);
  let conflicts = changes.map(change => ({id: conflictId([change]), changes: [change]}));
  try {
    state = validate(state);
  } catch {
    // Retain a valid working graph and apply every independent change we can validate.
    // Changes that only work together remain one explicit choice.
    let linked = differences(remote, state);
    state = remote;
    let applied = true;
    while (applied && linked.length) {
      const remaining = linked.filter(change => {
        try {
          state = validate(replace(state, change.path, change.local));
          return false;
        } catch {
          return true;
        }
      });
      applied = remaining.length !== linked.length;
      linked = remaining;
    }
    conflicts = conflicts.filter(item => {
      try {
        validate(resolveConflict(state, item, true));
        return true;
      } catch {
        linked.push(...item.changes);
        return false;
      }
    });
    if (linked.length) conflicts.push({id: conflictId(linked), changes: linked});
  }
  const previous = deferred.filter(item => !conflicts.some(conflict => conflict.id === item.id))
    .map(item => ({...item, changes: item.changes.map(change => ({...change, remote: at(state, change.path)}))}))
    .filter(item => item.changes.some(change => !same(change.local, change.remote)));
  return {state, conflicts: [...previous, ...conflicts], pending: !same(state, remote)};
}

export function resolveConflict(state, conflict, useLocal) {
  // Cloud is already the working value. A deferred local value is applied only on request.
  return useLocal ? conflict.changes.reduce((result, {path, local}) => replace(result, path, local), state) : state;
}

export function sameConflict(left, right) {
  return same(left, right);
}
