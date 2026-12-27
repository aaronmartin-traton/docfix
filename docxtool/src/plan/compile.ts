import { DocxError } from '../errors.ts';
import { alignSequences } from '../diff/align.ts';
import { locatorWithinRowScope, rowScope } from '../diff/scope.ts';
import type { Block, DocModel, Row, Table } from '../model/types.ts';
import { resolveLocator } from '../model/resolve.ts';
import { getProfile } from '../profiles/index.ts';
import type { Profile } from '../profiles/types.ts';
import type { DiffResult, Hunk } from '../diff/types.ts';
import type { Op } from './types.ts';

interface BlockRef {
  readonly block: Block;
  readonly container: string;
  readonly story: string;
  readonly position: number;
}

interface Anchor {
  readonly after?: string;
  readonly before?: string;
}

interface RequirementRange {
  readonly startLoc: string;
  readonly endLoc: string;
}

interface ExpandedSelection {
  readonly hunks: Hunk[];
  readonly emptyRequirements: Hunk[];
}

export interface PlanResult {
  readonly ops: Op[];
  readonly skipped: { readonly hunk: string; readonly reason: string }[];
}

function collectRefs(model: DocModel): BlockRef[] {
  const result: BlockRef[] = [];
  const positions = new Map<string, number>();

  const append = (blocks: readonly Block[], story: string, container: string): void => {
    for (const block of blocks) {
      const key = `${story}\u0000${container}`;
      const position = positions.get(key) ?? 0;
      positions.set(key, position + 1);
      result.push({ block, container, story, position });

      if (block.kind !== 'tbl') continue;

      for (const row of block.rows) {
        for (const cell of row.cells) append(cell.blocks, story, cell.loc);
      }
    }
  };

  for (const story of model.stories) append(story.blocks, story.id, story.id);

  return result;
}

function blockText(block: Block, view: DiffResult['view']): string {
  if (block.kind === 'p') return block.text(view);
  const rows: string[] = [];

  for (const row of block.rows) rows.push(row.text(view));

  return rows.join('\n');
}

function refMap(refs: readonly BlockRef[]): Map<string, BlockRef> {
  const result = new Map<string, BlockRef>();

  for (const ref of refs) result.set(ref.block.loc, ref);

  return result;
}


function contextPairs(hunks: readonly Hunk[]): Map<string, string> {
  const result = new Map<string, string>();

  for (const hunk of hunks) {
    if (hunk.op === 'moved' || hunk.oldLoc === undefined || hunk.newLoc === undefined) continue;
    result.set(hunk.newLoc, hunk.oldLoc);
  }

  return result;
}

function refGroups(refs: readonly BlockRef[]): Map<string, BlockRef[]> {
  const result = new Map<string, BlockRef[]>();

  for (const ref of refs) {
    const key = `${ref.story}\u0000${ref.container}`;
    const group = result.get(key);

    if (group === undefined) result.set(key, [ref]);
    else group.push(ref);
  }

  return result;
}

function alignmentKey(ref: BlockRef, sharedIds: ReadonlySet<string>, profile: Profile, view: DiffResult['view']): string {
  if (ref.block.kind === 'p' && ref.block.paraId !== undefined && sharedIds.has(ref.block.paraId)) return `paragraph-id\u0000${ref.block.paraId}`;

  return `${ref.block.kind}\u0000${profile.normalize(blockText(ref.block, view))}`;
}

function alignedBlocks(
  aRefs: readonly BlockRef[],
  bRefs: readonly BlockRef[],
  hunks: readonly Hunk[],
  profile: Profile,
  view: DiffResult['view'],
): Map<string, string> {
  const aByLoc = refMap(aRefs);
  const bByLoc = refMap(bRefs);
  const pairs = contextPairs(hunks);
  const result = new Map<string, string>();
  const usedA = new Set<string>();
  const usedB = new Set<string>();

  for (const [bLoc, aLoc] of pairs) {
    const aRef = aByLoc.get(aLoc);
    const bRef = bByLoc.get(bLoc);

    if (aRef === undefined || bRef === undefined || aRef.story !== bRef.story || aRef.container !== bRef.container || aRef.block.kind !== bRef.block.kind) continue;
    result.set(bLoc, aLoc);
    usedA.add(aLoc);
    usedB.add(bLoc);
  }

  const aGroups = refGroups(aRefs);
  const bGroups = refGroups(bRefs);

  for (const [key, bGroup] of bGroups) {
    const aGroup = aGroups.get(key);

    if (aGroup === undefined) continue;
    const remainingA = aGroup.filter((ref) => !usedA.has(ref.block.loc));
    const remainingB = bGroup.filter((ref) => !usedB.has(ref.block.loc));
    const sharedIds = new Set<string>();

    for (const ref of remainingA) if (ref.block.kind === 'p' && ref.block.paraId !== undefined) sharedIds.add(ref.block.paraId);

    for (const ref of remainingB) if (ref.block.kind === 'p' && ref.block.paraId !== undefined) sharedIds.add(ref.block.paraId);

    const edits = alignSequences(
      remainingA,
      remainingB,
      (ref) => alignmentKey(ref, sharedIds, profile, view),
      (ref) => alignmentKey(ref, sharedIds, profile, view),
    );

    for (const edit of edits) {
      if (edit.op !== 'equal' || edit.leftIndex === undefined || edit.rightIndex === undefined) continue;
      const aRef = remainingA[edit.leftIndex];
      const bRef = remainingB[edit.rightIndex];

      if (aRef === undefined || bRef === undefined) continue;
      result.set(bRef.block.loc, aRef.block.loc);
      usedA.add(aRef.block.loc);
      usedB.add(bRef.block.loc);
    }
  }

  return result;
}

function locatorRangeParts(loc: string): readonly [string, string] | undefined {
  const separator = loc.indexOf('..');

  if (separator < 0 || separator !== loc.lastIndexOf('..')) return undefined;

  return [loc.slice(0, separator), loc.slice(separator + 2)];
}

function refsForLocator(model: DocModel, refs: readonly BlockRef[], loc: string): BlockRef[] {
  const resolved = resolveLocator(model, loc);
  const blocks = resolved.kind === 'range' ? resolved.blocks : resolved.kind === 'paragraph' ? [resolved.paragraph] : resolved.kind === 'table' ? [resolved.table] : [];
  const byLoc = refMap(refs);
  const result: BlockRef[] = [];

  for (const block of blocks) {
    const ref = byLoc.get(block.loc);

    if (ref !== undefined) result.push(ref);
  }

  if (result.length > 0 || locatorRangeParts(loc) === undefined) return result;
  const range = locatorRangeParts(loc);

  if (range === undefined) return result;
  const start = byLoc.get(range[0]);
  const end = byLoc.get(range[1]);

  if (start === undefined || end === undefined || start.container !== end.container || start.story !== end.story || start.position > end.position) return result;

  for (const ref of refs) {
    if (ref.container === start.container && ref.story === start.story && ref.position >= start.position && ref.position <= end.position) result.push(ref);
  }

  return result;
}

function isRemoved(loc: string, removedLocs: ReadonlySet<string>): boolean {
  for (const removed of removedLocs) if (loc === removed || loc.startsWith(`${removed}:`)) return true;

  return false;
}

function removedBlockLocs(a: DocModel, aRefs: readonly BlockRef[], selected: readonly Hunk[]): Set<string> {
  const result = new Set<string>();

  for (const hunk of selected) {
    if ((hunk.op !== 'removed' && hunk.op !== 'moved') || hunk.oldLoc === undefined) continue;
    const range = locatorRangeParts(hunk.oldLoc);

    if (range !== undefined) {
      for (const ref of refsForLocator(a, aRefs, hunk.oldLoc)) result.add(ref.block.loc);
    } else {
      result.add(hunk.oldLoc);

      for (const ref of aRefs) if (ref.block.loc.startsWith(`${hunk.oldLoc}:`)) result.add(ref.block.loc);
    }
  }

  return result;
}

function anchorForBlock(
  model: DocModel,
  refs: readonly BlockRef[],
  aByLoc: ReadonlyMap<string, BlockRef>,
  aligned: ReadonlyMap<string, string>,
  sourceLoc: string,
  hunk: Hunk,
  removed: ReadonlySet<string>,
): Anchor {
  const source = refsForLocator(model, refs, sourceLoc);
  const first = source[0];
  const last = source[source.length - 1];

  if (first === undefined || last === undefined) return {};
  const container = refs.filter((ref) => ref.story === first.story && ref.container === first.container);
  const firstIndex = container.findIndex((ref) => ref.block.loc === first.block.loc);
  const lastIndex = container.findIndex((ref) => ref.block.loc === last.block.loc);

  for (let index = firstIndex - 1; index >= 0; index -= 1) {
    const candidate = container[index];
    const aLoc = candidate === undefined ? undefined : aligned.get(candidate.block.loc);

    if (aLoc !== undefined && !isRemoved(aLoc, removed)) return { after: aLoc };
  }

  for (let index = lastIndex + 1; index < container.length; index += 1) {
    const candidate = container[index];
    const aLoc = candidate === undefined ? undefined : aligned.get(candidate.block.loc);

    if (aLoc !== undefined && !isRemoved(aLoc, removed)) return { before: aLoc };
  }

  if (hunk.oldLoc !== undefined && !isRemoved(hunk.oldLoc, removed)) {
    const oldRef = aByLoc.get(hunk.oldLoc);

    if (oldRef !== undefined) return { after: hunk.oldLoc };
  }

  return {};
}

function rowTableLoc(loc: string): string | undefined {
  const match = /^(.*):r\d+$/u.exec(loc);

  return match?.[1];
}

function tableRefs(refs: readonly BlockRef[]): BlockRef[] {
  const result: BlockRef[] = [];

  for (const ref of refs) if (ref.block.kind === 'tbl') result.push(ref);

  return result;
}

function keyedOverlap(left: Table, right: Table, profile: Profile, view: DiffResult['view']): number {
  const rightKeys = new Set<string>();

  for (const row of right.rows) {
    const key = profile.rowKey(right, row, view);

    if (key !== undefined) rightKeys.add(key);
  }

  let score = 0;

  for (const row of left.rows) {
    const key = profile.rowKey(left, row, view);

    if (key !== undefined && rightKeys.has(key)) score += 1;
  }

  return score;
}

function tableForB(
  bTable: Table,
  bRef: BlockRef,
  aTables: readonly BlockRef[],
  bTables: readonly BlockRef[],
  profile: Profile,
  view: DiffResult['view'],
): Table | undefined {
  const candidates: BlockRef[] = [];

  for (const ref of aTables) if (ref.story === bRef.story && ref.container === bRef.container) candidates.push(ref);

  if (candidates.length === 0) return undefined;

  let best: BlockRef | undefined;
  let bestScore = 0;

  for (const candidate of candidates) {
    if (candidate.block.kind !== 'tbl') continue;
    const score = keyedOverlap(candidate.block, bTable, profile, view);

    if (score > bestScore) {
      best = candidate;
      bestScore = score;
    }
  }

  if (best !== undefined) return best.block.kind === 'tbl' ? best.block : undefined;

  for (const candidate of candidates) if (candidate.block.loc === bTable.loc && candidate.block.kind === 'tbl') return candidate.block;

  const bOrdinal = bTables.filter((ref) => ref.story === bRef.story && ref.container === bRef.container).findIndex((ref) => ref.block.loc === bTable.loc);
  const aOrdinal = candidates[bOrdinal];

  return aOrdinal?.block.kind === 'tbl' ? aOrdinal.block : undefined;
}

function alignRows(
  aTable: Table,
  bTable: Table,
  context: ReadonlyMap<string, string>,
  profile: Profile,
  view: DiffResult['view'],
): Map<string, string> {
  const result = new Map<string, string>();
  const used = new Set<string>();

  for (let bIndex = 0; bIndex < bTable.rows.length; bIndex += 1) {
    const bRow = bTable.rows[bIndex];

    if (bRow === undefined) continue;
    const candidates: Row[] = [];
    const key = profile.rowKey(bTable, bRow, view);

    if (key !== undefined) {
      for (const aRow of aTable.rows) if (!used.has(aRow.loc) && profile.rowKey(aTable, aRow, view) === key) candidates.push(aRow);
    }

    let match = nearestRow(candidates, bIndex);

    if (match === undefined) {
      const normalized = profile.normalize(bRow.text(view));

      for (let aIndex = 0; aIndex < aTable.rows.length; aIndex += 1) {
        const aRow = aTable.rows[aIndex];

        if (aRow !== undefined && !used.has(aRow.loc) && profile.normalize(aRow.text(view)) === normalized) candidates.push(aRow);
      }

      match = nearestRow(candidates, bIndex);
    }

    if (match === undefined) {
      const oldLoc = context.get(bRow.loc);
      const candidate = oldLoc === undefined ? undefined : aTable.rows.find((row) => row.loc === oldLoc);

      if (candidate !== undefined && !used.has(candidate.loc)) match = candidate;
    }

    if (match === undefined) {
      const candidate = aTable.rows.find((row) => row.loc === bRow.loc);

      if (candidate !== undefined && !used.has(candidate.loc)) match = candidate;
    }

    if (match === undefined) continue;
    result.set(bRow.loc, match.loc);
    used.add(match.loc);
  }

  return result;
}

function nearestRow(candidates: readonly Row[], targetIndex: number): Row | undefined {
  let nearest: Row | undefined;
  let distance = Number.POSITIVE_INFINITY;

  for (const row of candidates) {
    const match = /:r(\d+)$/u.exec(row.loc);
    const index = Number(match?.[1]);
    const currentDistance = Math.abs(index - targetIndex);

    if (currentDistance < distance || (currentDistance === distance && nearest !== undefined && index < Number(/:r(\d+)$/u.exec(nearest.loc)?.[1]))) {
      nearest = row;
      distance = currentDistance;
    }
  }

  return nearest;
}

function anchorForRow(
  table: Table,
  sourceLoc: string,
  aligned: ReadonlyMap<string, string>,
  removed: ReadonlySet<string>,
): Anchor {
  const sourceIndex = table.rows.findIndex((row) => row.loc === sourceLoc);

  if (sourceIndex < 0) return {};

  for (let index = sourceIndex - 1; index >= 0; index -= 1) {
    const row = table.rows[index];
    const aLoc = row === undefined ? undefined : aligned.get(row.loc);

    if (aLoc !== undefined && !isRemoved(aLoc, removed)) return { after: aLoc };
  }

  for (let index = sourceIndex + 1; index < table.rows.length; index += 1) {
    const row = table.rows[index];
    const aLoc = row === undefined ? undefined : aligned.get(row.loc);

    if (aLoc !== undefined && !isRemoved(aLoc, removed)) return { before: aLoc };
  }

  return {};
}

function paragraphLocatorRange(loc: string): { readonly container: string; readonly first: number; readonly last: number } | undefined {
  const parts = locatorRangeParts(loc);
  const first = parts === undefined ? loc : parts[0];
  const last = parts === undefined ? loc : parts[1];
  const firstMatch = /^(.*p)(\d+)$/u.exec(first);
  const lastMatch = /^(.*p)(\d+)$/u.exec(last);
  const container = firstMatch?.[1];
  const lastContainer = lastMatch?.[1];
  const firstIndex = Number(firstMatch?.[2]);
  const lastIndex = Number(lastMatch?.[2]);

  if (container === undefined || container !== lastContainer || !Number.isSafeInteger(firstIndex) || !Number.isSafeInteger(lastIndex)) return undefined;

  return { container, first: firstIndex, last: lastIndex };
}

function containsLoc(range: RequirementRange, loc: string): boolean {
  // Table requirements span several rows (heading, body, Last Modified), so their end locator sits in
  // a different row container than their start.
  const rows = rowScope(range.startLoc, range.endLoc);

  if (rows !== undefined && locatorWithinRowScope(rows, loc)) return true;

  const requirement = paragraphLocatorRange(`${range.startLoc}..${range.endLoc}`);
  const candidate = paragraphLocatorRange(loc);

  if (requirement === undefined || candidate === undefined || requirement.container !== candidate.container) return false;

  return candidate.last >= requirement.first && candidate.first <= requirement.last;
}

function expandedSelection(diff: DiffResult, a: DocModel, b: DocModel, hunkIds: readonly string[] | 'all'): ExpandedSelection {
  const selectedIds = new Set<string>();

  if (hunkIds === 'all') {
    for (const hunk of diff.hunks) selectedIds.add(hunk.id);
  } else {
    const known = new Set<string>();

    for (const hunk of diff.hunks) known.add(hunk.id);

    for (const id of hunkIds) {
      if (!known.has(id)) throw new DocxError('USAGE', `Unknown hunk id: ${id}`);
      selectedIds.add(id);
    }
  }

  const profile = getProfile(diff.profile);
  const aRequirements = profile.requirements(a, diff.view);
  const bRequirements = profile.requirements(b, diff.view);

  const selectedRequirements: Hunk[] = [];

  for (const hunk of diff.hunks) if (selectedIds.has(hunk.id) && hunk.kind === 'requirement') selectedRequirements.push(hunk);
  const emptyRequirements: Hunk[] = [];

  for (const requirementHunk of selectedRequirements) {
    const oldRange = requirementHunk.key === undefined || requirementHunk.oldLoc === undefined
      ? undefined
      : aRequirements.find((requirement) => requirement.id === requirementHunk.key && requirement.startLoc === requirementHunk.oldLoc);

    const newRange = requirementHunk.key === undefined || requirementHunk.newLoc === undefined
      ? undefined
      : bRequirements.find((requirement) => requirement.id === requirementHunk.key && requirement.startLoc === requirementHunk.newLoc);

    let matched = false;

    for (const hunk of diff.hunks) {
      if (hunk.kind === 'requirement') continue;
      const oldMatches = oldRange !== undefined && hunk.oldLoc !== undefined && containsLoc(oldRange, hunk.oldLoc);
      const newMatches = newRange !== undefined && hunk.newLoc !== undefined && containsLoc(newRange, hunk.newLoc);

      if (oldMatches || newMatches) {
        selectedIds.add(hunk.id);
        matched = true;
      }
    }

    if (!matched) emptyRequirements.push(requirementHunk);
  }

  const hunks: Hunk[] = [];

  for (const hunk of diff.hunks) if (selectedIds.has(hunk.id) && hunk.kind !== 'requirement') hunks.push(hunk);

  return { hunks, emptyRequirements };
}

function aCommentForB(a: DocModel, bComment: DocModel['comments'][number]): string | undefined {
  const direct = a.comments.find((comment) => comment.id === bComment.id);

  if (direct !== undefined) return direct.id;

  if (bComment.paraId !== undefined) {
    const byParaId = a.comments.find((comment) => comment.paraId === bComment.paraId);

    if (byParaId !== undefined) return byParaId.id;
  }

  const byBody = a.comments.find((comment) => comment.author === bComment.author && comment.date === bComment.date && comment.text === bComment.text);

  return byBody?.id;
}

interface HunkCompilation {
  readonly ops: readonly Op[];
  readonly reason: string | undefined;
}

function failed(reason: string): HunkCompilation {
  return { ops: [], reason };
}

function compiled(...ops: Op[]): HunkCompilation {
  return { ops, reason: undefined };
}

function compileHunk(
  hunk: Hunk,
  a: DocModel,
  b: DocModel,
  bRefs: readonly BlockRef[],
  aByLoc: ReadonlyMap<string, BlockRef>,
  bByLoc: ReadonlyMap<string, BlockRef>,
  blockAlignment: ReadonlyMap<string, string>,
  tableMap: ReadonlyMap<string, Table>,
  rowAlignment: ReadonlyMap<string, ReadonlyMap<string, string>>,
  removed: ReadonlySet<string>,
  diff: DiffResult,
): HunkCompilation {

  if (hunk.kind === 'paragraph' && hunk.key === 'TOC') return failed('TOC field result: update fields in Word (F9) after patching');

  if (hunk.kind === 'paragraph' && hunk.op === 'changed' && (locatorRangeParts(hunk.oldLoc ?? '') !== undefined || locatorRangeParts(hunk.newLoc ?? '') !== undefined)) {
    return failed('range paragraph changes are not supported by the plan compiler');
  }

  if (hunk.kind === 'paragraph' || hunk.kind === 'table') {
    if (hunk.op === 'removed') {
      if (hunk.oldLoc === undefined) return failed('missing A-side locator');

      return compiled({ op: 'deleteBlocks', loc: hunk.oldLoc });
    }

    if (hunk.op === 'added') {
      if (hunk.newLoc === undefined) return failed('missing B-side source locator');
      const anchor = anchorForBlock(b, bRefs, aByLoc, blockAlignment, hunk.newLoc, hunk, removed);

      return compiled({ op: 'copyBlocks', from: hunk.newLoc, ...anchor });
    }

    if (hunk.op === 'moved') {
      if (hunk.oldLoc === undefined || hunk.newLoc === undefined) return failed('move is missing a source or destination locator');
      const anchor = anchorForBlock(b, bRefs, aByLoc, blockAlignment, hunk.newLoc, hunk, removed);

      return compiled(
        { op: 'deleteBlocks', loc: hunk.oldLoc },
        { op: 'copyBlocks', from: hunk.newLoc, ...anchor },
      );
    }

    if (hunk.kind === 'paragraph' && hunk.oldLoc !== undefined && hunk.newText !== undefined) {
      return compiled({ op: 'replaceText', loc: hunk.oldLoc, text: hunk.newText });
    }

    return failed(`${hunk.kind} changes are not supported by the plan compiler`);
  }

  if (hunk.kind === 'row') {
    if (hunk.op === 'removed' && hunk.oldLoc !== undefined) return compiled({ op: 'deleteRow', loc: hunk.oldLoc });

    if (hunk.op === 'added' && hunk.newLoc !== undefined) {
      const bTableLoc = rowTableLoc(hunk.newLoc);
      const table = bTableLoc === undefined ? undefined : tableMap.get(bTableLoc);

      if (table === undefined || bTableLoc === undefined) return failed('could not align the B-side table with an A-side table');
      const sourceTableRef = bByLoc.get(bTableLoc);
      const sourceTable = sourceTableRef?.block.kind === 'tbl' ? sourceTableRef.block : undefined;
      const alignedRows = rowAlignment.get(bTableLoc);
      const anchor = sourceTable === undefined || alignedRows === undefined ? {} : anchorForRow(sourceTable, hunk.newLoc, alignedRows, removed);

      return compiled({ op: 'copyRow', from: hunk.newLoc, table: table.loc, ...anchor });
    }

    return failed('row changes other than addition or removal are not supported by the plan compiler');
  }

  if (hunk.kind === 'cell' && hunk.op === 'changed' && hunk.oldLoc !== undefined && hunk.newText !== undefined) {
    return compiled({ op: 'setCell', loc: hunk.oldLoc, text: hunk.newText });
  }

  if (hunk.kind === 'comment') {
    if (hunk.op === 'removed' && hunk.key !== undefined) return compiled({ op: 'deleteComment', comment: hunk.key });

    if (hunk.op === 'added' && hunk.key !== undefined) {
      const comment = b.comments.find((item) => item.id === hunk.key);

      if (comment === undefined) return failed('added comment was not found in the B model');

      if (comment.parentId !== undefined) {
        const parent = b.comments.find((item) => item.id === comment.parentId);
        const targetParent = parent === undefined ? undefined : aCommentForB(a, parent);

        if (targetParent === undefined) return failed('reply parent has no A-side comment locator');

        return compiled({ op: 'replyComment', comment: targetParent, text: comment.text });
      }

      const newLoc = comment.anchorLoc;
      const targetLoc = newLoc === undefined ? undefined : blockAlignment.get(newLoc);
      const target = targetLoc === undefined ? undefined : aByLoc.get(targetLoc);

      if (target === undefined || target.block.kind !== 'p') return failed('comment anchor has no aligned A-side paragraph');
      const find = comment.anchorText.length > 0 && target.block.text(diff.view).includes(comment.anchorText) ? comment.anchorText : undefined;

      if (find === undefined) return compiled({ op: 'addComment', loc: target.block.loc, text: comment.text });

      return compiled({ op: 'addComment', loc: target.block.loc, find, text: comment.text });
    }

    if (hunk.op === 'changed' && hunk.key !== undefined && hunk.notes.some((note) => note.startsWith('done '))) {
      const bComment = b.comments.find((item) => item.id === hunk.key);
      const targetComment = bComment === undefined ? undefined : aCommentForB(a, bComment);

      if (targetComment === undefined) return failed('comment state change has no A-side comment');

      if (hunk.newText === 'true') return compiled({ op: 'resolveComment', comment: targetComment });

      if (hunk.newText === 'false') return compiled({ op: 'reopenComment', comment: targetComment });
    }

    return failed('comment change is not an add, removal, or done-state toggle');
  }

  return failed(`${hunk.kind} hunks are not supported by the plan compiler`);
}

interface InsertionPlacement {
  readonly bucket: string;
  readonly order: number;
}

interface OperationGroup {
  readonly ops: readonly Op[];
  readonly placement: InsertionPlacement | undefined;
}

function insertionPlacement(hunk: Hunk, ops: readonly Op[], b: DocModel, bRefs: readonly BlockRef[], bByLoc: ReadonlyMap<string, BlockRef>): InsertionPlacement | undefined {
  if ((hunk.kind === 'paragraph' || hunk.kind === 'table') && (hunk.op === 'added' || hunk.op === 'moved') && hunk.newLoc !== undefined) {
    let insertion: Extract<Op, { readonly op: 'copyBlocks' }> | undefined;

    for (const op of ops) if (op.op === 'copyBlocks') insertion = op;

    if (insertion === undefined) return undefined;
    const source = refsForLocator(b, bRefs, hunk.newLoc)[0];

    if (source === undefined) return undefined;
    const anchor = insertion.after === undefined ? insertion.before === undefined ? 'end' : `before:${insertion.before}` : `after:${insertion.after}`;

    return { bucket: JSON.stringify(['blocks', source.story, source.container, anchor]), order: source.position };
  }

  if (hunk.kind === 'row' && hunk.op === 'added' && hunk.newLoc !== undefined) {
    let insertion: Extract<Op, { readonly op: 'copyRow' }> | undefined;

    for (const op of ops) if (op.op === 'copyRow') insertion = op;

    if (insertion === undefined) return undefined;
    const sourceTableLoc = rowTableLoc(hunk.newLoc);
    const sourceRef = sourceTableLoc === undefined ? undefined : bByLoc.get(sourceTableLoc);
    const sourceTable = sourceRef?.block.kind === 'tbl' ? sourceRef.block : undefined;
    const rowIndex = sourceTable?.rows.findIndex((row) => row.loc === hunk.newLoc) ?? -1;

    if (rowIndex < 0) return undefined;
    const anchor = insertion.after === undefined ? insertion.before === undefined ? 'end' : `before:${insertion.before}` : `after:${insertion.after}`;

    return { bucket: JSON.stringify(['rows', insertion.table, anchor]), order: rowIndex };
  }

  return undefined;
}

function orderOperationGroups(groups: readonly OperationGroup[]): OperationGroup[] {
  const result: OperationGroup[] = [];
  const buckets = new Map<string, number[]>();

  for (let index = 0; index < groups.length; index += 1) {
    const group = groups[index];

    if (group === undefined) continue;
    result.push(group);

    if (group.placement === undefined) continue;
    let indices = buckets.get(group.placement.bucket);

    if (indices === undefined) {
      indices = [];
      buckets.set(group.placement.bucket, indices);
    }

    indices.push(index);
  }

  for (const indices of buckets.values()) {
    if (indices.length < 2) continue;
    const bucket: OperationGroup[] = [];

    for (const index of indices) {
      const group = groups[index];

      if (group !== undefined) bucket.push(group);
    }

    bucket.sort((left, right) => (left.placement?.order ?? 0) - (right.placement?.order ?? 0));

    for (let index = 0; index < indices.length; index += 1) {
      const destination = indices[index];
      const group = bucket[index];

      if (destination !== undefined && group !== undefined) result[destination] = group;
    }
  }

  return result;
}

export function compilePlan(
  diff: DiffResult,
  a: DocModel,
  b: DocModel,
  hunkIds: readonly string[] | 'all',
): PlanResult {
  const selection = expandedSelection(diff, a, b, hunkIds);
  const aRefs = collectRefs(a);
  const bRefs = collectRefs(b);
  const aByLoc = refMap(aRefs);
  const bByLoc = refMap(bRefs);
  const profile = getProfile(diff.profile);
  const blockAlignment = alignedBlocks(aRefs, bRefs, diff.hunks, profile, diff.view);
  const removed = removedBlockLocs(a, aRefs, selection.hunks);
  const aTables = tableRefs(aRefs);
  const bTables = tableRefs(bRefs);
  const context = contextPairs(diff.hunks);
  const tableMap = new Map<string, Table>();
  const rowAlignment = new Map<string, ReadonlyMap<string, string>>();

  for (const bRef of bTables) {
    if (bRef.block.kind !== 'tbl') continue;
    const aTable = tableForB(bRef.block, bRef, aTables, bTables, profile, diff.view);

    if (aTable === undefined) continue;
    tableMap.set(bRef.block.loc, aTable);
    rowAlignment.set(bRef.block.loc, alignRows(aTable, bRef.block, context, profile, diff.view));
  }

  const groups: OperationGroup[] = [];
  const skipped: { hunk: string; reason: string }[] = [];

  for (const empty of selection.emptyRequirements) skipped.push({ hunk: empty.id, reason: `${empty.key ?? 'requirement'} has no paragraph or cell changes inside it, so there is nothing to compile` });

  for (const hunk of selection.hunks) {
    const result = compileHunk(hunk, a, b, bRefs, aByLoc, bByLoc, blockAlignment, tableMap, rowAlignment, removed, diff);

    if (result.ops.length > 0) groups.push({ ops: result.ops, placement: insertionPlacement(hunk, result.ops, b, bRefs, bByLoc) });
    else skipped.push({ hunk: hunk.id, reason: result.reason ?? 'hunk could not be compiled' });
  }

  const ops: Op[] = [];

  for (const group of orderOperationGroups(groups)) ops.push(...group.ops);

  return { ops, skipped };
}
