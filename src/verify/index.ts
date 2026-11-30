import { diffModels } from '../diff/index.ts';
import { alignSequences } from '../diff/align.ts';
import type { Hunk, GuardFinding } from '../diff/types.ts';
import { runGuard } from '../guard/index.ts';
import { loadModel } from '../model/index.ts';
import { resolveLocator } from '../model/resolve.ts';
import type { Block, DocModel } from '../model/types.ts';
import type { AppliedOp } from '../patch/types.ts';
import type { Profile } from '../profiles/types.ts';
import { parseXml } from '../xml/index.ts';

export interface VerifyViolation {
  readonly check: string;
  readonly message: string;
  readonly hunk?: string;
}

export interface VerifyWarning {
  readonly check: string;
  readonly message: string;
  readonly hunk?: string;
}

export interface VerifyReport {
  readonly status: 'PASS' | 'FAIL';
  readonly violations: readonly VerifyViolation[];
  readonly warnings: readonly VerifyWarning[];
}

interface ParagraphRange {
  readonly prefix: string;
  readonly first: number;
  readonly last: number;
}

interface BlockLocation {
  readonly loc: string;
  readonly story: string;
  readonly container: string;
  readonly index: number;
  readonly paraId: string | undefined;
  readonly kind: Block['kind'];
  readonly text: string;
}


function stripBodyPrefix(location: string): string {
  return location.startsWith('body:') ? location.slice('body:'.length) : location;
}

function paragraphRange(location: string): ParagraphRange | undefined {
  const normalized = stripBodyPrefix(location);
  const rangeSeparator = normalized.indexOf('..');

  if (rangeSeparator < 0 || rangeSeparator !== normalized.lastIndexOf('..')) {
    const single = /^(.*?p)(\d+)$/u.exec(normalized);
    const prefix = single?.[1];
    const indexText = single?.[2];

    if (prefix === undefined || indexText === undefined) return undefined;
    const index = Number(indexText);

    return Number.isSafeInteger(index) ? { prefix, first: index, last: index } : undefined;
  }

  const firstMatch = /^(.*?p)(\d+)$/u.exec(normalized.slice(0, rangeSeparator));
  const prefix = firstMatch?.[1];
  const firstText = firstMatch?.[2];
  const endText = normalized.slice(rangeSeparator + 2);
  const shortLastMatch = /^p(\d+)$/u.exec(endText);
  const qualifiedLastMatch = shortLastMatch === null ? /^(.*?p)(\d+)$/u.exec(endText) : undefined;
  const lastPrefix = qualifiedLastMatch?.[1];
  const lastIndexText = shortLastMatch?.[1] ?? qualifiedLastMatch?.[2];

  if (prefix === undefined || firstText === undefined || lastIndexText === undefined) return undefined;

  const first = Number(firstText);
  const last = Number(lastIndexText);

  if (!Number.isSafeInteger(first) || !Number.isSafeInteger(last) || first > last) return undefined;

  if (lastPrefix !== undefined && lastPrefix !== prefix) return undefined;

  return { prefix, first, last };
}

function paragraphWithin(region: string, candidate: string): boolean {
  const regionRange = paragraphRange(region);
  const candidateRange = paragraphRange(candidate);

  if (regionRange === undefined || candidateRange === undefined || regionRange.prefix !== candidateRange.prefix) return false;

  return candidateRange.first >= regionRange.first && candidateRange.last <= regionRange.last;
}

function locatorWithin(region: string, candidate: string): boolean {
  const normalizedRegion = stripBodyPrefix(region);
  const normalizedCandidate = stripBodyPrefix(candidate);

  if (normalizedRegion === normalizedCandidate || normalizedCandidate.startsWith(`${normalizedRegion}:`)) return true;

  if (paragraphWithin(normalizedRegion, normalizedCandidate)) return true;

  const candidateRangeSeparator = normalizedCandidate.indexOf('..');

  if (candidateRangeSeparator < 0 || candidateRangeSeparator !== normalizedCandidate.lastIndexOf('..')) return false;

  const first = normalizedCandidate.slice(0, candidateRangeSeparator);
  const end = normalizedCandidate.slice(candidateRangeSeparator + 2);
  const firstRange = paragraphRange(first);

  const last = /^p\d+$/u.test(end) && firstRange !== undefined
    ? `${firstRange.prefix}${end}`
    : end;

  return locatorWithin(normalizedRegion, first) && locatorWithin(normalizedRegion, last);
}

function locatorAdjacentToAnchor(anchor: string, candidate: string): boolean {
  const normalizedAnchor = stripBodyPrefix(anchor);
  const normalizedCandidate = stripBodyPrefix(candidate);

  if (locatorWithin(normalizedAnchor, normalizedCandidate) || locatorWithin(normalizedCandidate, normalizedAnchor)) return true;

  const anchorRange = paragraphRange(normalizedAnchor);
  const candidateRange = paragraphRange(normalizedCandidate);

  if (anchorRange !== undefined && candidateRange !== undefined && anchorRange.prefix === candidateRange.prefix) {
    return Math.abs(anchorRange.first - candidateRange.last) <= 1 || Math.abs(candidateRange.first - anchorRange.last) <= 1;
  }

  const anchorParts = /^(.*):r(\d+)$/u.exec(normalizedAnchor);
  const candidateParts = /^(.*):r(\d+)$/u.exec(normalizedCandidate);
  const anchorTable = anchorParts?.[1];
  const candidateTable = candidateParts?.[1];
  const anchorRowText = anchorParts?.[2];
  const candidateRowText = candidateParts?.[2];

  if (anchorTable !== undefined && anchorTable === candidateTable && anchorRowText !== undefined && candidateRowText !== undefined) {
    return Math.abs(Number(anchorRowText) - Number(candidateRowText)) <= 1;
  }

  return false;
}

function blockLocations(model: DocModel): BlockLocation[] {
  const result: BlockLocation[] = [];

  const collect = (blocks: readonly Block[], story: string, container: string): void => {
    for (let index = 0; index < blocks.length; index += 1) {
      const block = blocks[index];

      if (block === undefined) continue;
      const text = block.kind === 'p' ? block.text('accepted') : block.rows.map((row) => row.text('accepted')).join('\n');

      result.push({ loc: block.loc, story, container, index, paraId: block.kind === 'p' ? block.paraId : undefined, kind: block.kind, text });

      if (block.kind !== 'tbl') continue;

      for (const row of block.rows) {
        for (const cell of row.cells) collect(cell.blocks, story, `${container}>${row.loc}:${cell.loc}`);
      }
    }
  };

  for (const story of model.stories) collect(story.blocks, story.id, story.id);

  return result;
}

interface RequirementScope {
  readonly startLoc: string;
  readonly endLoc: string;
}

function requirementScopes(model: DocModel, profile: Profile): Map<string, RequirementScope[]> {
  const result = new Map<string, RequirementScope[]>();

  for (const requirement of profile.requirements(model, 'accepted')) {
    let scopes = result.get(requirement.id);

    if (scopes === undefined) {
      scopes = [];
      result.set(requirement.id, scopes);
    }

    scopes.push({ startLoc: requirement.startLoc, endLoc: requirement.endLoc });
  }

  return result;
}

interface RowScope {
  readonly table: string;
  readonly firstRow: number;
  readonly lastRow: number;
}

function rowScope(startLoc: string, endLoc: string): RowScope | undefined {
  const pattern = /^(.*?t\d+):r(\d+):c\d+/u;
  const first = pattern.exec(stripBodyPrefix(startLoc));
  const last = pattern.exec(stripBodyPrefix(endLoc));

  if (first === null || last === null || first[1] !== last[1]) return undefined;

  return { table: first[1] ?? '', firstRow: Number(first[2]), lastRow: Number(last[2]) };
}

function locatorWithinRowScope(scope: RowScope, candidate: string): boolean {
  const normalized = stripBodyPrefix(candidate);
  const prefix = `${scope.table}:r`;

  if (!normalized.startsWith(prefix)) return false;

  const row = /^(\d+)/u.exec(normalized.slice(prefix.length));

  return row !== null && Number(row[1]) >= scope.firstRow && Number(row[1]) <= scope.lastRow;
}

function locatorWithinRequirement(scopes: readonly RequirementScope[] | undefined, candidate: string): boolean {
  if (scopes === undefined) return false;
  const candidateRange = paragraphRange(candidate);

  for (const scope of scopes) {
    const rows = rowScope(scope.startLoc, scope.endLoc);

    if (rows !== undefined && locatorWithinRowScope(rows, candidate)) return true;

    const first = paragraphRange(scope.startLoc);
    const last = paragraphRange(scope.endLoc);

    if (candidateRange === undefined || first === undefined || last === undefined) continue;

    if (first.prefix !== last.prefix || first.prefix !== candidateRange.prefix) continue;

    if (candidateRange.first >= first.first && candidateRange.last <= last.last) return true;
  }

  return false;
}

interface BlockLocationAlignment {
  readonly inputToOutput: ReadonlyMap<string, BlockLocation>;
  readonly outputToInput: ReadonlyMap<string, BlockLocation>;
}

function locationGroups(locations: readonly BlockLocation[]): Map<string, BlockLocation[]> {
  const result = new Map<string, BlockLocation[]>();

  for (const location of locations) {
    const key = `${location.story}\u0000${location.container}`;
    const group = result.get(key);

    if (group === undefined) result.set(key, [location]);
    else group.push(location);
  }

  return result;
}

function locationKey(location: BlockLocation, sharedIds: ReadonlySet<string>): string {
  if (location.kind === 'p' && location.paraId !== undefined && sharedIds.has(location.paraId)) return `paragraph-id\u0000${location.paraId}`;

  return `${location.kind}\u0000${location.text}`;
}

function alignBlockLocations(input: readonly BlockLocation[], output: readonly BlockLocation[]): BlockLocationAlignment {
  const inputGroups = locationGroups(input);
  const outputGroups = locationGroups(output);
  const inputToOutput = new Map<string, BlockLocation>();
  const outputToInput = new Map<string, BlockLocation>();

  for (const [key, outputGroup] of outputGroups) {
    const inputGroup = inputGroups.get(key);

    if (inputGroup === undefined) continue;
    const sharedIds = new Set<string>();

    for (const location of inputGroup) if (location.paraId !== undefined) sharedIds.add(location.paraId);

    for (const location of outputGroup) if (location.paraId !== undefined) sharedIds.add(location.paraId);

    const edits = alignSequences(inputGroup, outputGroup, (location) => locationKey(location, sharedIds), (location) => locationKey(location, sharedIds));

    for (const edit of edits) {
      if (edit.op !== 'equal' || edit.leftIndex === undefined || edit.rightIndex === undefined) continue;
      const inputLocation = inputGroup[edit.leftIndex];
      const outputLocation = outputGroup[edit.rightIndex];

      if (inputLocation === undefined || outputLocation === undefined) continue;
      inputToOutput.set(inputLocation.loc, outputLocation);
      outputToInput.set(outputLocation.loc, inputLocation);
    }
  }

  return { inputToOutput, outputToInput };
}

interface BlockSpan {
  readonly first: BlockLocation;
  readonly last: BlockLocation;
}

function blockSpan(location: string, outputLocations: readonly BlockLocation[]): BlockSpan | undefined {
  const normalized = stripBodyPrefix(location);
  const separator = normalized.indexOf('..');

  if (separator < 0) {
    const block = outputLocations.find((item) => item.loc === normalized);

    return block === undefined ? undefined : { first: block, last: block };
  }

  const range = paragraphRange(normalized);

  if (range === undefined) return undefined;
  const first = outputLocations.find((item) => item.loc === `${range.prefix}${range.first}`);
  const last = outputLocations.find((item) => item.loc === `${range.prefix}${range.last}`);

  if (first === undefined || last === undefined || first.story !== last.story || first.container !== last.container || first.index > last.index) return undefined;

  return { first, last };
}

function blockAdjacentToAnchor(anchor: string, candidate: string, inputLocations: readonly BlockLocation[], outputLocations: readonly BlockLocation[], alignment: BlockLocationAlignment): boolean {
  const normalizedAnchor = stripBodyPrefix(anchor);
  const sourceAnchor = inputLocations.find((location) => location.loc === normalizedAnchor);

  const outputAnchor = sourceAnchor === undefined ? undefined : alignment.inputToOutput.get(sourceAnchor.loc)
    ?? outputLocations.find((location) => location.loc === normalizedAnchor && location.story === sourceAnchor.story && location.container === sourceAnchor.container);

  const span = blockSpan(candidate, outputLocations);

  if (sourceAnchor === undefined || outputAnchor === undefined || span === undefined) return false;

  if (outputAnchor.story !== span.first.story || outputAnchor.container !== span.first.container || span.first.story !== span.last.story || span.first.container !== span.last.container) return false;

  if (span.first.index > outputAnchor.index) {
    for (const location of outputLocations) {
      if (location.story === outputAnchor.story && location.container === outputAnchor.container && location.index > outputAnchor.index && location.index <= span.last.index && alignment.outputToInput.has(location.loc)) return false;
    }

    return true;
  }

  if (span.last.index < outputAnchor.index) {
    for (const location of outputLocations) {
      if (location.story === outputAnchor.story && location.container === outputAnchor.container && location.index >= span.first.index && location.index < outputAnchor.index && alignment.outputToInput.has(location.loc)) return false;
    }

    return true;
  }

  return false;
}

function blocksAdjacent(region: string, candidate: string, input: DocModel, output: DocModel): boolean {
  const inputLocations = blockLocations(input);
  const outputLocations = blockLocations(output);

  return blockAdjacentToAnchor(region, candidate, inputLocations, outputLocations, alignBlockLocations(inputLocations, outputLocations));
}



function commentPackagePart(input: DocModel, part: string | undefined): boolean {
  if (part === undefined) return false;
  const normalized = part.toLowerCase();
  const main = input.pkg.mainPart;
  const separator = main.lastIndexOf('/');
  const directory = separator < 0 ? '' : main.slice(0, separator + 1);
  const fileName = separator < 0 ? main : main.slice(separator + 1);
  const relationships = `${directory}_rels/${fileName}.rels`.toLowerCase();

  return normalized === '[content_types].xml'
    || normalized === relationships
    || /(?:^|\/)(?:comments[^/]*|people)\.xml$/u.test(normalized);
}

function commentOperationTouches(input: DocModel, hunk: Hunk, operation: AppliedOp): boolean {
  const op = operation.op;

  const commentOperation = op.op === 'addComment' || op.op === 'replyComment' || op.op === 'resolveComment'
    || op.op === 'reopenComment' || op.op === 'deleteComment';

  if (!commentOperation) return false;

  if (hunk.kind === 'part') return [hunk.oldLoc, hunk.newLoc].some((part) => commentPackagePart(input, part));

  if (op.op === 'addComment') return false;

  if (hunk.key === op.comment) return true;

  const comment = input.comments.find((item) => item.id === op.comment);
  const anchorLoc = comment?.anchorLoc;

  if (anchorLoc === undefined) return false;

  return [hunk.oldLoc, hunk.newLoc].some((location) => location !== undefined
    && (locatorWithin(anchorLoc, location) || locatorWithin(location, anchorLoc)));
}

/** Tests locator nesting, ranges, and inserted blocks adjacent to their anchors. */
export function locatorContainsOrAdjacent(region: string, candidate: string, input?: DocModel, output?: DocModel): boolean {
  return locatorWithin(region, candidate)
    || locatorAdjacentToAnchor(region, candidate)
    || (input !== undefined && output !== undefined && blocksAdjacent(region, candidate, input, output));
}

function hunkIsWithinAppliedRegion(
  hunk: Hunk,
  applied: readonly AppliedOp[],
  input: DocModel,
  inputLocations: readonly BlockLocation[],
  outputLocations: readonly BlockLocation[],
  alignment: BlockLocationAlignment,
  requirements: ReadonlyMap<string, readonly RequirementScope[]>,
  importedParts: ReadonlySet<string>,
): boolean {
  const hunkLocations = [hunk.oldLoc, hunk.newLoc].filter((location): location is string => location !== undefined);

  for (const operation of applied) {
    if ((hunk.kind === 'comment' || hunk.kind === 'part') && commentOperationTouches(input, hunk, operation)) return true;

    const copiesContent = operation.op.op === 'copyBlocks' || operation.op.op === 'copyRow';

    if (hunk.kind === 'part' && copiesContent && hunkLocations.some((location) => importedParts.has(location))) return true;

    for (const touched of operation.touched) {

      if (hunk.kind === 'requirement' && hunk.key !== undefined && locatorWithinRequirement(requirements.get(hunk.key), touched)) return true;

      for (const location of hunkLocations) {
        if (locatorWithin(touched, location)) return true;

        const insertsBlocks = operation.op.op === 'copyBlocks' || operation.op.op === 'insertParagraphs';

        if (hunk.op === 'added' && (locatorAdjacentToAnchor(touched, location)
          || (insertsBlocks && blockAdjacentToAnchor(touched, location, inputLocations, outputLocations, alignment)))) return true;

        if (hunk.op === 'moved' && location === hunk.newLoc && hunk.oldLoc !== undefined
          && locatorWithin(touched, hunk.oldLoc) && locatorAdjacentToAnchor(touched, location)) return true;
      }
    }
  }

  return false;
}


function guardKey(finding: GuardFinding): string {
  return `${finding.code}\u0000${finding.severity}\u0000${finding.message}`;
}

/** Findings `runGuard` reports for `output` that `runGuard` does not already report for `input`. */
export function newGuardFindings(input: DocModel, output: DocModel, profile: Profile): GuardFinding[] {
  const baselineCounts = new Map<string, number>();

  for (const finding of runGuard(input, input, profile)) {
    const key = guardKey(finding);
    baselineCounts.set(key, (baselineCounts.get(key) ?? 0) + 1);
  }

  const result: GuardFinding[] = [];

  for (const finding of runGuard(input, output, profile)) {
    const key = guardKey(finding);
    const baseline = baselineCounts.get(key) ?? 0;

    if (baseline > 0) baselineCounts.set(key, baseline - 1);
    else result.push(finding);
  }

  return result;
}

function equalBytes(left: Uint8Array, right: Uint8Array): boolean {
  if (left.length !== right.length) return false;

  for (let index = 0; index < left.length; index += 1) if (left[index] !== right[index]) return false;

  return true;
}

function equalZipEntry(left: DocModel['pkg']['zip']['entries'][number], right: DocModel['pkg']['zip']['entries'][number]): boolean {
  const a = left.header;
  const b = right.header;

  return left.name === right.name
    && left.method === right.method
    && left.crc32 === right.crc32
    && left.compressedSize === right.compressedSize
    && left.uncompressedSize === right.uncompressedSize
    && a.version === b.version
    && a.versionMadeBy === b.versionMadeBy
    && a.flags === b.flags
    && a.dosTime === b.dosTime
    && a.dosDate === b.dosDate
    && a.internalAttributes === b.internalAttributes
    && a.externalAttributes === b.externalAttributes
    && equalBytes(a.extra, b.extra)
    && equalBytes(a.localExtra, b.localExtra)
    && equalBytes(a.comment, b.comment)
    && equalBytes(left.raw, right.raw);
}

function blockParts(block: Block): string[] {
  const parts = new Set<string>([block.part]);

  if (block.kind === 'tbl') {
    for (const row of block.rows) {
      for (const cell of row.cells) {
        for (const nested of cell.blocks) for (const part of blockParts(nested)) parts.add(part);
      }
    }
  }

  return Array.from(parts);
}

function commentChangedParts(input: DocModel, output: DocModel): string[] {
  const parts = new Set<string>(['[Content_Types].xml']);
  const main = input.pkg.mainPart;
  const separator = main.lastIndexOf('/');
  const directory = separator < 0 ? '' : main.slice(0, separator + 1);
  const fileName = separator < 0 ? main : main.slice(separator + 1);

  parts.add(`${directory}_rels/${fileName}.rels`);

  for (const entry of [...input.pkg.zip.entries, ...output.pkg.zip.entries]) {
    if (/(?:^|\/)(?:comments[^/]*|people)\.(?:xml|rels)$/iu.test(entry.name)) parts.add(entry.name);
  }

  return Array.from(parts);
}

function inferredChangedParts(input: DocModel, output: DocModel, applied: readonly AppliedOp[]): string[] {
  const parts = new Set<string>();
  const commentOps = new Set(['addComment', 'replyComment', 'resolveComment', 'reopenComment', 'deleteComment']);

  for (const operation of applied) {
    if (commentOps.has(operation.op.op)) {
      for (const part of commentChangedParts(input, output)) parts.add(part);
    }

    for (const touched of operation.touched) {
      try {
        const resolved = resolveLocator(input, touched);

        if (resolved.kind === 'paragraph') parts.add(resolved.paragraph.part);
        else if (resolved.kind === 'table') parts.add(resolved.table.part);
        else if (resolved.kind === 'row' || resolved.kind === 'cell') parts.add(resolved.table.part);
        else for (const block of resolved.blocks) for (const part of blockParts(block)) parts.add(part);
      } catch {
        // Comment ids and source-side locators do not resolve in the target model.
      }
    }
  }

  return Array.from(parts);
}

function untouchedPartViolations(
  input: DocModel,
  output: DocModel,
  changedParts: readonly string[],
): VerifyViolation[] {
  const changed = new Set(changedParts.map((part) => part.toLowerCase()));
  const inputEntries = new Map(input.pkg.zip.entries.map((entry) => [entry.name.toLowerCase(), entry]));
  const outputEntries = new Map(output.pkg.zip.entries.map((entry) => [entry.name.toLowerCase(), entry]));
  const allNames = new Set([...inputEntries.keys(), ...outputEntries.keys()]);
  const violations: VerifyViolation[] = [];

  for (const name of allNames) {
    if (changed.has(name)) continue;

    const before = inputEntries.get(name);
    const after = outputEntries.get(name);

    if (before === undefined || after === undefined || !equalZipEntry(before, after)) {
      violations.push({ check: 'untouched-parts', message: `ZIP member ${before?.name ?? after?.name ?? name} changed outside the patch changedParts list.` });
    }
  }

  return violations;
}

function outputParseViolations(output: DocModel): VerifyViolation[] {
  const violations: VerifyViolation[] = [];

  for (const entry of output.pkg.zip.entries) {
    const contentType = output.pkg.contentType(entry.name) ?? '';
    const isXml = /\.(?:xml|rels|vml)$/iu.test(entry.name) || /(?:\+xml|\/xml)$/iu.test(contentType);

    if (!isXml) continue;

    try {
      parseXml(output.pkg.bytes(entry.name));
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      violations.push({ check: 'output-xml', message: `${entry.name} does not parse: ${message}` });
    }
  }

  try {
    loadModel(output.pkg);
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    violations.push({ check: 'output-model', message: `Output could not be loaded as a DOCX model: ${message}` });
  }

  return violations;
}

export function verifyPatch(
  input: DocModel,
  output: DocModel,
  applied: readonly AppliedOp[],
  tracked: boolean,
  profile: Profile,
  changedParts?: readonly string[],
): VerifyReport {
  const violations: VerifyViolation[] = [];
  const warnings: VerifyWarning[] = [];
  const inputLocations = blockLocations(input);
  const outputLocations = blockLocations(output);
  const alignment = alignBlockLocations(inputLocations, outputLocations);
  const requirements = requirementScopes(input, profile);
  const acceptedDiff = diffModels(input, output, profile, 'accepted', 'input', 'output');

  for (const hunk of acceptedDiff.hunks) {
    if (profile.name === 'ae' && hunk.kind === 'requirement' && hunk.notes.includes('lastModified TW token did not advance or is missing')) {
      warnings.push({
        check: 'requirement-tw-token',
        message: `Requirement ${hunk.key ?? '(unknown)'} has a missing or unchanged Last Modified TW token.`,
        hunk: hunk.id,
      });
    }

    if (!hunkIsWithinAppliedRegion(hunk, applied, input, inputLocations, outputLocations, alignment, requirements, new Set(changedParts ?? []))) {
      violations.push({
        check: 'planned-scope',
        message: `Accepted-view change is outside every applied operation's touched region (${hunk.kind}: ${hunk.notes.join('; ')}).`,
        hunk: hunk.id,
      });
    }
  }

  const allTracked = applied.every((operation) => operation.op.tracked ?? tracked);

  if (allTracked) {
    const originalDiff = diffModels(input, output, profile, 'original', 'input', 'output');

    for (const hunk of originalDiff.hunks) {
      if (hunk.kind === 'paragraph' || hunk.kind === 'table' || hunk.kind === 'row' || hunk.kind === 'cell' || hunk.kind === 'requirement') {
        violations.push({
          check: 'tracked-original-view',
          message: `Tracked patch changed original-view ${hunk.kind} content.`,
          hunk: hunk.id,
        });
      }
    }
  }

  for (const finding of newGuardFindings(input, output, profile)) {
    violations.push({ check: 'guard', message: `${finding.code}: ${finding.message}` });
  }

  violations.push(...untouchedPartViolations(input, output, changedParts ?? inferredChangedParts(input, output, applied)));
  violations.push(...outputParseViolations(output));

  return { status: violations.length === 0 ? 'PASS' : 'FAIL', violations, warnings };
}
