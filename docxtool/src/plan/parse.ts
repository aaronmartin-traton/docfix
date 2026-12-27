import { DocxError } from '../errors.ts';
import type { Op, OpBase } from './types.ts';

interface MutableBaseFields {
  id?: string;
  tracked?: boolean;
}

interface AnchorFields {
  after?: string;
  before?: string;
}


function isStringValue(value: string | number | boolean | null): value is string {
  return value !== null && String(value) === value;
}

function invalid(line: number, message: string): never {
  throw new DocxError('USAGE', `line ${line}: ${message}`);
}

function parsedOp(lineText: string, line: number): Op {
  let raw: ReturnType<typeof JSON.parse>;

  try {
    raw = JSON.parse(lineText);
  } catch {
    return invalid(line, 'invalid JSON');
  }

  if (raw === null || Array.isArray(raw) || Object(raw) !== raw) return invalid(line, 'operation must be a JSON object');

  if (!isStringValue(raw.op)) return invalid(line, 'op must be a string');

  const opName = raw.op;
  const allowed = new Set<string>(['op', 'id', 'tracked']);

  const validateKeys = (): void => {
    for (const key of Object.keys(raw)) if (!allowed.has(key)) invalid(line, `unknown field "${key}"`);
  };

  const optionalString = (key: string): string | undefined => {
    if (!Object.hasOwn(raw, key)) return undefined;
    const value = raw[key];

    if (!isStringValue(value)) return invalid(line, `${key} must be a string`);

    return value;
  };

  const requiredString = (key: string): string => {
    const value = optionalString(key);

    if (value === undefined) return invalid(line, `missing required field "${key}"`);

    return value;
  };

  const optionalBoolean = (key: string): boolean | undefined => {
    if (!Object.hasOwn(raw, key)) return undefined;
    const value = raw[key];

    if (value !== true && value !== false) return invalid(line, `${key} must be a boolean`);

    return value;
  };

  const optionalOccurrence = (): number | undefined => {
    if (!Object.hasOwn(raw, 'occurrence')) return undefined;
    const value = raw.occurrence;

    if (!Number.isSafeInteger(value) || value < 1) return invalid(line, 'occurrence must be a positive integer');

    return value;
  };

  const stringArray = (key: string): string[] => {
    if (!Object.hasOwn(raw, key) || !Array.isArray(raw[key])) return invalid(line, `missing or invalid required field "${key}"`);
    const result: string[] = [];

    for (const value of raw[key]) {
      if (!isStringValue(value)) return invalid(line, `${key} must contain only strings`);
      result.push(value);
    }

    return result;
  };

  const baseFields = (id: string | undefined, tracked: boolean | undefined): OpBase => {
    const result: MutableBaseFields = {};

    if (id !== undefined) result.id = id;

    if (tracked !== undefined) result.tracked = tracked;

    return result;
  };

  const oneAnchor = (): AnchorFields => {
    const after = optionalString('after');
    const before = optionalString('before');

    if ((after === undefined) === (before === undefined)) return invalid(line, 'exactly one of "after" or "before" is required');
    const result: AnchorFields = {};

    if (after !== undefined) result.after = after;

    if (before !== undefined) result.before = before;

    return result;
  };

  const optionalAnchor = (): AnchorFields => {
    const after = optionalString('after');
    const before = optionalString('before');

    if (after !== undefined && before !== undefined) return invalid(line, 'only one of "after" or "before" is allowed');
    const result: AnchorFields = {};

    if (after !== undefined) result.after = after;

    if (before !== undefined) result.before = before;

    return result;
  };

  const id = optionalString('id');
  const tracked = optionalBoolean('tracked');
  const base = baseFields(id, tracked);

  switch (opName) {
    case 'replaceText': {
      for (const key of ['loc', 'find', 'occurrence', 'text']) allowed.add(key);
      validateKeys();
      const loc = requiredString('loc');
      const find = optionalString('find');
      const occurrence = optionalOccurrence();

      if (occurrence !== undefined && find === undefined) return invalid(line, 'occurrence requires "find"');
      const result = { op: opName, ...base, loc, text: requiredString('text') };

      if (find !== undefined) Object.assign(result, { find });

      if (occurrence !== undefined) Object.assign(result, { occurrence });

      return result;
    }

    case 'insertText': {
      for (const key of ['loc', 'after', 'before', 'occurrence', 'text']) allowed.add(key);
      validateKeys();
      const loc = requiredString('loc');
      const anchor = oneAnchor();
      const occurrence = optionalOccurrence();
      const result = { op: opName, ...base, loc, ...anchor, text: requiredString('text') };

      if (occurrence !== undefined) Object.assign(result, { occurrence });

      return result;
    }

    case 'deleteText': {
      for (const key of ['loc', 'find', 'occurrence']) allowed.add(key);
      validateKeys();
      const loc = requiredString('loc');
      const find = requiredString('find');
      const occurrence = optionalOccurrence();
      const result = { op: opName, ...base, loc, find };

      if (occurrence !== undefined) Object.assign(result, { occurrence });

      return result;
    }

    case 'insertParagraphs': {
      for (const key of ['after', 'before', 'paragraphs', 'template']) allowed.add(key);
      validateKeys();
      const anchor = oneAnchor();
      const result = { op: opName, ...base, ...anchor, paragraphs: stringArray('paragraphs') };
      const template = optionalString('template');

      if (template !== undefined) Object.assign(result, { template });

      return result;
    }

    case 'deleteBlocks': {
      allowed.add('loc');
      validateKeys();

      return { op: opName, ...base, loc: requiredString('loc') };
    }

    case 'copyBlocks': {
      for (const key of ['from', 'after', 'before']) allowed.add(key);
      validateKeys();
      const anchor = optionalAnchor();

      return { op: opName, ...base, from: requiredString('from'), ...anchor };
    }

    case 'insertRow': {
      for (const key of ['table', 'after', 'before', 'cells', 'template']) allowed.add(key);
      validateKeys();
      const anchor = optionalAnchor();
      const result = { op: opName, ...base, table: requiredString('table'), ...anchor, cells: stringArray('cells') };
      const template = optionalString('template');

      if (template !== undefined) Object.assign(result, { template });

      return result;
    }

    case 'copyRow': {
      for (const key of ['from', 'table', 'after', 'before']) allowed.add(key);
      validateKeys();
      const anchor = optionalAnchor();

      return { op: opName, ...base, from: requiredString('from'), table: requiredString('table'), ...anchor };
    }

    case 'deleteRow': {
      allowed.add('loc');
      validateKeys();

      return { op: opName, ...base, loc: requiredString('loc') };
    }

    case 'setCell': {
      for (const key of ['loc', 'text']) allowed.add(key);
      validateKeys();

      return { op: opName, ...base, loc: requiredString('loc'), text: requiredString('text') };
    }

    case 'addComment': {
      for (const key of ['loc', 'find', 'occurrence', 'text']) allowed.add(key);
      validateKeys();
      const loc = requiredString('loc');
      const find = optionalString('find');
      const occurrence = optionalOccurrence();

      if (occurrence !== undefined && find === undefined) return invalid(line, 'occurrence requires "find"');
      const result = { op: opName, ...base, loc, text: requiredString('text') };

      if (find !== undefined) Object.assign(result, { find });

      if (occurrence !== undefined) Object.assign(result, { occurrence });

      return result;
    }

    case 'replyComment': {
      for (const key of ['comment', 'text']) allowed.add(key);
      validateKeys();

      return { op: opName, ...base, comment: requiredString('comment'), text: requiredString('text') };
    }

    case 'resolveComment':
    case 'reopenComment':
    case 'deleteComment': {
      allowed.add('comment');
      validateKeys();

      return { op: opName, ...base, comment: requiredString('comment') };
    }

    case 'acceptRevision':
    case 'rejectRevision': {
      allowed.add('revision');
      validateKeys();

      return { op: opName, ...base, revision: requiredString('revision') };
    }

    default:
      return invalid(line, `unknown operation "${opName}"`);
  }
}

export function parseOps(jsonl: string): Op[] {
  const ops: Op[] = [];
  const lines = jsonl.split(/\r?\n/u);

  for (let index = 0; index < lines.length; index += 1) {
    const line = lines[index];

    if (line === undefined || line.trim().length === 0) continue;
    ops.push(parsedOp(line, index + 1));
  }

  return ops;
}
