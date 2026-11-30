import { DocxError } from '../errors.ts';
import { diffModels } from '../diff/index.ts';
import { stripBodyPrefix } from '../diff/scope.ts';
import type { Hunk, HunkKind } from '../diff/types.ts';
import type { Comment, DocModel } from '../model/types.ts';
import type { AppliedOp } from '../patch/types.ts';
import type { Op } from '../plan/types.ts';
import type { Profile } from '../profiles/types.ts';
import { verifyPatch } from '../verify/index.ts';
import { canonicalXml } from '../xml/canonical.ts';
import type { VerifyReport, VerifyViolation, VerifyWarning } from '../verify/index.ts';
import { commentComIndex, resolveComHints } from './locators.ts';
import type { ComOperation } from './types.ts';

export interface ComApplyPlan {
  readonly operations: readonly ComOperation[];
  /** Expected `AppliedOp[]` of the same operations, for post-apply verification. */
  readonly applied: readonly AppliedOp[];
}

interface MatchFields {
  find?: string;
  occurrence?: number;
}

interface AnchorFields {
  after?: string;
  before?: string;
}

interface CompiledOperation {
  readonly operation: ComOperation;
  readonly touched: readonly string[];
}

type Compilation =
  | { readonly supported: true; readonly compiled: CompiledOperation }
  | { readonly supported: false; readonly reason: string };

/**
 * Word re-serializes these on every save; they are not content edits made by the ops.
 */
const WORD_SERIALIZATION_KINDS: ReadonlySet<HunkKind> = new Set<HunkKind>(['metadata', 'part', 'revision', 'section']);

/** Routine package member names listed in the grouped rewrite warning before it says "and N more". */
const SHOWN_MEMBERS = 4;

const SERIALIZED_KIND_LABELS: Readonly<Partial<Record<HunkKind, string>>> = {
  metadata: 'document properties',
  revision: 'revision bookkeeping',
  section: 'section properties',
};

/**
 * Whether Word's own save can legitimately produce this hunk kind in the original view: package
 * parts, core properties, existing revision markup, comment threads (comments are not revisions),
 * and field/section bookkeeping. Body content kinds stay violations so a tracked op that Word
 * applied directly is caught.
 */
function isWordSaveViewKind(kind: HunkKind): boolean {
  switch (kind) {
    case 'metadata':
    case 'part':
    case 'revision':
    case 'comment':
    case 'field':
    case 'section':
      return true;
    case 'paragraph':
    case 'table':
    case 'row':
    case 'cell':
    case 'requirement':
    case 'media':
      return false;
  }
}

function unsupported(reason: string): Compilation {
  return { supported: false, reason };
}

function compiled(operation: ComOperation, touched: readonly string[]): Compilation {
  return { supported: true, compiled: { operation, touched } };
}

function matchFields(find: string | undefined, occurrence: number | undefined): MatchFields {
  const fields: MatchFields = {};

  if (find !== undefined) fields.find = find;

  if (occurrence !== undefined) fields.occurrence = occurrence;

  return fields;
}

function anchorFields(after: string | undefined, before: string | undefined): AnchorFields {
  const fields: AnchorFields = {};

  if (after !== undefined) fields.after = after;

  if (before !== undefined) fields.before = before;

  return fields;
}

function commentAnchor(comment: Comment | undefined): readonly string[] {
  return comment?.anchorLoc === undefined ? [] : [comment.anchorLoc];
}

function compileOperation(model: DocModel, op: Op, tracked: boolean): Compilation {
  if (op.tracked !== undefined && op.tracked !== tracked) {
    return unsupported('per-op "tracked" is not supported by the Word executor; choose it for the whole run with --direct');
  }

  switch (op.op) {
    case 'replaceText': {
      const resolved = resolveComHints(model, op.loc);

      if (!resolved.supported) return resolved;

      if (resolved.hint.paragraphIndex === undefined && resolved.hint.cellIndex === undefined) {
        return unsupported('replaceText requires a paragraph or cell locator');
      }

      return compiled(
        { op: 'replaceText', loc: op.loc, text: op.text, ...matchFields(op.find, op.occurrence), ...resolved.hint },
        [op.loc],
      );
    }

    case 'setCell': {
      const resolved = resolveComHints(model, op.loc);

      if (!resolved.supported) return resolved;

      if (resolved.hint.cellIndex === undefined) return unsupported('setCell requires a cell locator');

      return compiled({ op: 'setCell', loc: op.loc, text: op.text, ...resolved.hint }, [op.loc]);
    }

    case 'insertRow': {
      const table = resolveComHints(model, op.table);
      const anchorLoc = op.after ?? op.before;

      if (!table.supported) return table;

      if (table.hint.tableIndex === undefined || table.hint.rowIndex !== undefined) return unsupported(`${op.table} is not a table locator`);

      if (anchorLoc === undefined) return unsupported('insertRow requires after or before');

      const anchor = resolveComHints(model, anchorLoc);

      if (!anchor.supported) return anchor;

      if (anchor.hint.rowIndex === undefined || anchor.hint.cellIndex !== undefined || anchor.hint.tableIndex !== table.hint.tableIndex) {
        return unsupported(`${anchorLoc} is not a row of ${op.table}`);
      }

      const hints = op.after === undefined
        ? { tableIndex: table.hint.tableIndex, beforeRowIndex: anchor.hint.rowIndex }
        : { tableIndex: table.hint.tableIndex, afterRowIndex: anchor.hint.rowIndex };

      return compiled(
        { op: 'insertRow', table: op.table, cells: op.cells, ...anchorFields(op.after, op.before), ...hints },
        [anchorLoc, op.table],
      );
    }

    case 'deleteRow': {
      const resolved = resolveComHints(model, op.loc);

      if (!resolved.supported) return resolved;

      if (resolved.hint.tableIndex === undefined || resolved.hint.rowIndex === undefined || resolved.hint.cellIndex !== undefined) {
        return unsupported('deleteRow requires a row locator');
      }

      return compiled({ op: 'deleteRow', loc: op.loc, ...resolved.hint }, [op.loc]);
    }

    case 'insertParagraphs': {
      const anchorLoc = op.after ?? op.before;

      if (anchorLoc === undefined) return unsupported('insertParagraphs requires after or before');
      const anchor = resolveComHints(model, anchorLoc);

      if (!anchor.supported) return anchor;

      if (anchor.hint.paragraphIndex === undefined) return unsupported(`${anchorLoc} is not a paragraph locator`);

      const hints = op.after === undefined
        ? { beforeParagraphIndex: anchor.hint.paragraphIndex }
        : { afterParagraphIndex: anchor.hint.paragraphIndex };

      return compiled(
        { op: 'insertParagraphs', paragraphs: op.paragraphs, ...anchorFields(op.after, op.before), ...hints },
        [anchorLoc],
      );
    }

    case 'addComment': {
      const resolved = resolveComHints(model, op.loc);

      if (!resolved.supported) return resolved;

      if (resolved.hint.paragraphIndex === undefined && resolved.hint.cellIndex === undefined) {
        return unsupported('addComment requires a paragraph or cell locator');
      }

      return compiled(
        { op: 'addComment', loc: op.loc, text: op.text, ...matchFields(op.find, op.occurrence), ...resolved.hint },
        [op.loc],
      );
    }

    case 'replyComment': {
      const comment = model.comments.find((item) => item.id === op.comment);

      return compiled(
        { op: 'replyComment', comment: op.comment, text: op.text, commentId: commentComIndex(model, op.comment) },
        commentAnchor(comment),
      );
    }

    case 'resolveComment':
      return compiled(
        { op: 'resolveComment', comment: op.comment, commentId: commentComIndex(model, op.comment) },
        commentAnchor(model.comments.find((item) => item.id === op.comment)),
      );

    case 'reopenComment':
      return compiled(
        { op: 'reopenComment', comment: op.comment, commentId: commentComIndex(model, op.comment) },
        commentAnchor(model.comments.find((item) => item.id === op.comment)),
      );

    case 'deleteComment':
      return compiled(
        { op: 'deleteComment', comment: op.comment, commentId: commentComIndex(model, op.comment) },
        commentAnchor(model.comments.find((item) => item.id === op.comment)),
      );

    default:
      return unsupported('the Word executor does not support this operation type');
  }
}

/**
 * Maps ops to Word COM operations. Nothing runs when any op is unsupported: the whole plan is
 * rejected with one USAGE error that lists every rejected op, id, and reason.
 */
export function planComApply(model: DocModel, ops: readonly Op[], tracked: boolean): ComApplyPlan {
  const operations: ComOperation[] = [];
  const applied: AppliedOp[] = [];
  const rejected: string[] = [];
  const removedRows = new Set<string>();
  const replacedCells = new Set<string>();
  const deletedComments = new Set<string>();

  for (let index = 0; index < ops.length; index += 1) {
    const op = ops[index];

    if (op === undefined) continue;
    let compilation = compileOperation(model, op, tracked);

    if (compilation.supported) {
      const { operation, touched } = compilation.compiled;

      for (const locator of touched) {
        const loc = stripBodyPrefix(locator);
        let invalidated = removedRows.has(loc);

        for (let end = loc.lastIndexOf(':'); !invalidated && end > 0; end = loc.lastIndexOf(':', end - 1)) {
          const ancestor = loc.slice(0, end);

          invalidated = removedRows.has(ancestor) || replacedCells.has(ancestor);
        }

        if (invalidated) {
          compilation = unsupported(`original target ${locator} is removed or replaced by an earlier operation`);
          break;
        }
      }

      if ('comment' in operation && deletedComments.size > 0) {
        let id: string | undefined = operation.comment;

        for (let depth = 0; id !== undefined && depth < model.comments.length; depth += 1) {
          if (deletedComments.has(id)) {
            compilation = unsupported(`comment ${operation.comment} is removed by an earlier operation`);
            break;
          }

          const current: string = id;

          id = model.comments.find((comment) => comment.id === current)?.parentId;
        }
      }

      if (compilation.supported) {
        if (operation.op === 'deleteRow') removedRows.add(stripBodyPrefix(operation.loc));
        else if (operation.op === 'deleteComment') deletedComments.add(operation.comment);
        else if (operation.op === 'setCell' || (operation.op === 'replaceText' && operation.cellIndex !== undefined && !operation.find)) {
          replacedCells.add(stripBodyPrefix(operation.loc));
        }
      }
    }

    if (!compilation.supported) {
      rejected.push(`#${index} ${op.id === undefined ? op.op : `${op.op} (${op.id})`}: ${compilation.reason}`);
      continue;
    }

    operations.push(compilation.compiled.operation);
    applied.push({ index, op, touched: compilation.compiled.touched });
  }

  if (rejected.length > 0) {
    throw new DocxError('USAGE', `Word COM apply cannot run these operations: ${rejected.join('; ')}.`);
  }

  return { operations, applied };
}

function warning(check: string, message: string, hunk: string | undefined): VerifyWarning {
  return hunk === undefined ? { check, message } : { check, message, hunk };
}

function normalizePunctuation(text: string): string {
  return text
    .replaceAll(/[\u2010-\u2015\u2212]/gu, '-')
    .replaceAll(/[\u2018\u2019\u201A\u201B\u201C\u201D\u201E\u201F]/gu, '\'')
    .replaceAll('\u00A0', ' ')
    .replaceAll('\u2009', ' ')
    .replaceAll('\u200B', '')
    .replaceAll(/\s+/gu, '');
}

/**
 * Word normalizes punctuation when it saves a document with tracked changes: `0x00 - No` becomes
 * `0x00- No`, NBSPs and dash variants are rewritten. Such a hunk must not read as an escape, but
 * any difference in words still does.
 */
function isPunctuationOnlyChange(oldText: string | undefined, newText: string | undefined): boolean {
  if (oldText === undefined || newText === undefined) return false;

  return normalizePunctuation(oldText) === normalizePunctuation(newText);
}

/** Whether both packages hold the same XML in this member, ignoring serialization and rsid bookkeeping. */
function sameXmlContent(input: DocModel, output: DocModel, member: string): boolean {
  try {
    const before = canonicalXml(input.pkg.bytes(member));

    return before !== undefined && before === canonicalXml(output.pkg.bytes(member));
  } catch {
    return false;
  }
}

/**
 * Package members Word rewrites on every save, whatever the content: the content-type map, every
 * relationship part (Word reorders and re-IDs them), and the core/app property parts.
 */
const WORD_SERIALIZED_PARTS: readonly string[] = [
  '[Content_Types].xml',
  'word/settings.xml',
  'word/webSettings.xml',
  'word/fontTable.xml',
  'word/people.xml',
];

export function isWordSerializedMember(message: string): boolean {
  const match = /ZIP member (\S+) changed/u.exec(message);
  const name = match?.[1];

  if (name === undefined) return false;

  return WORD_SERIALIZED_PARTS.includes(name)
    || name.endsWith('.rels')
    || name.startsWith('docProps/')
    || name.startsWith('docMetadata/')
    || name.startsWith('word/media/');
}

/**
 * Post-apply verification for a document Word serialized. Word rewrites package parts, core
 * properties, and existing revision markup whenever it serializes, so those are reported as
 * grouped `word-save` warnings; content changes outside every applied op stay violations.
 */
export function verifyWordApply(
  input: DocModel,
  output: DocModel,
  applied: readonly AppliedOp[],
  tracked: boolean,
  profile: Profile,
): VerifyReport {
  // No `changedParts` here: Word rewrites package members on save, so the caller's list would
  // silence exactly the drift this check exists to report. The ops' own parts are what verifyPatch
  // should expect to change.
  const report = verifyPatch(input, output, applied, tracked, profile);

  if (report.status === 'PASS') return report;

  const serializationHunks = new Set<string>();
  const acceptedHunks = new Map<string, Hunk>();
  const originalViewKinds = new Map<string, HunkKind>();

  for (const hunk of diffModels(input, output, profile, 'accepted', 'input', 'output').hunks) {
    acceptedHunks.set(hunk.id, hunk);

    if (WORD_SERIALIZATION_KINDS.has(hunk.kind)) serializationHunks.add(hunk.id);
  }

  for (const hunk of diffModels(input, output, profile, 'original', 'input', 'output').hunks) {
    originalViewKinds.set(hunk.id, hunk.kind);
  }

  const violations: VerifyViolation[] = [];
  const warnings: VerifyWarning[] = [...report.warnings];
  const routineMembers = new Set<string>();
  const otherMembers = new Set<string>();
  let rewrittenParts = 0;
  let customXmlItems = 0;
  let normalizedRevisionHunks = 0;
  const serializedKinds = new Map<HunkKind, string[]>();

  for (const violation of report.violations) {
    if (violation.check === 'planned-scope' && violation.hunk !== undefined && serializationHunks.has(violation.hunk)) {
      if (acceptedHunks.get(violation.hunk)?.kind === 'part') {
        rewrittenParts += 1;
        continue;
      }

      const hunk = acceptedHunks.get(violation.hunk);
      const notes = serializedKinds.get(hunk?.kind ?? 'part') ?? [];

      notes.push(...(hunk?.notes ?? []));
      serializedKinds.set(hunk?.kind ?? 'part', notes);
      continue;
    }

    if (violation.check === 'planned-scope' && violation.hunk !== undefined) {
      const hunk = acceptedHunks.get(violation.hunk);

      if (hunk !== undefined && isPunctuationOnlyChange(hunk.oldText, hunk.newText)) {
        warnings.push(warning('word-save', `Word normalized punctuation: ${violation.message}`, violation.hunk));
        continue;
      }
    }

    if (violation.check === 'guard' && violation.message.startsWith('CUSTOMXML_CHANGED')) {
      customXmlItems += 1;
      continue;
    }

    // Word rewrites every part it can re-serialize, so byte-identity of untouched package members
    // cannot hold. Content checks above stay strict.
    if (violation.check === 'untouched-parts') {
      const member = /ZIP member (\S+) changed/u.exec(violation.message)?.[1] ?? violation.message;

      // customXml items are renumbered on save; the guard reports any real content change.
      const routine = isWordSerializedMember(violation.message)
        || member.startsWith('customXml/')
        || sameXmlContent(input, output, member);

      (routine ? routineMembers : otherMembers).add(member);
      continue;
    }

    if (violation.check === 'tracked-original-view') {
      const kind = violation.hunk === undefined ? undefined : originalViewKinds.get(violation.hunk);

      if (kind !== undefined && isWordSaveViewKind(kind)) {
        normalizedRevisionHunks += 1;
        continue;
      }
    }

    violations.push(violation);
  }

  if (routineMembers.size > 0 || rewrittenParts > 0) {
    const names = [...routineMembers];
    const more = names.length > SHOWN_MEMBERS ? ` and ${names.length - SHOWN_MEMBERS} more` : '';
    const detail = names.length === 0 ? '' : ` (${names.slice(0, SHOWN_MEMBERS).join(', ')}${more})`;

    warnings.push(warning('word-save', `Word rewrote ${names.length > 0 ? names.length : rewrittenParts} package parts on save${detail}; serialization only, no content change.`, undefined));
  }

  if (otherMembers.size > 0) {
    warnings.push(warning('word-save', `Word changed the content of package members the ops did not touch: ${[...otherMembers].join(', ')}. Review them before keeping the save.`, undefined));
  }

  if (customXmlItems > 0) {
    warnings.push(warning('word-save', `Custom XML content differs after Word's save (${customXmlItems} finding${customXmlItems === 1 ? '' : 's'}); Word does not normally change it.`, undefined));
  }

  for (const [kind, notes] of serializedKinds) {
    const detail = notes.length === 0 ? '' : `: ${[...new Set(notes)].join('; ')}`;

    warnings.push(warning('word-save', `Word updated ${SERIALIZED_KIND_LABELS[kind] ?? kind} on save${detail}. Text in both views is unchanged.`, undefined));
  }

  if (normalizedRevisionHunks > 0) {
    warnings.push(warning('word-save', `Word normalized existing revision markup in ${normalizedRevisionHunks} hunk${normalizedRevisionHunks === 1 ? '' : 's'}; text in both views is unchanged.`, undefined));
  }

  return { status: violations.length === 0 ? 'PASS' : 'FAIL', violations, warnings };
}
