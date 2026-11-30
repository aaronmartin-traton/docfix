import type { DiffResult, Hunk, HunkKind, HunkOp } from '../diff/types.ts';
import { locatorWithinRowScope, rowScope } from '../diff/scope.ts';
import type { PageDiff } from '../render/index.ts';

interface ReportLine {
  readonly text: string;
  readonly hunk: boolean;
}

const KINDS: readonly HunkKind[] = [
  'paragraph', 'table', 'row', 'cell', 'requirement', 'comment', 'field', 'revision', 'section', 'media', 'metadata', 'part',
];

const OPS: readonly HunkOp[] = ['added', 'removed', 'changed', 'moved'];

function sortedEntries(values: ReadonlyMap<string, string>): string {
  const keys = [...values.keys()].sort();
  const entries: string[] = [];

  for (const key of keys) entries.push(`${key}=${values.get(key) ?? ''}`);

  return entries.length === 0 ? 'none' : entries.join(', ');
}

interface LocatorRange {
  readonly start: number;
  readonly end: number;
}

function plainText(text: string): string {
  return text.replace(/\r\n?/g, '\n').replace(/[^\S\n\t]+/g, ' ').trim();
}

function singleLinePreview(text: string): string {
  return text.replace(/\r\n?/g, '\n').replace(/\t/g, ' → ').replace(/\n/g, ' ⏎ ');
}

function inlineWords(hunk: Hunk): string {
  if (hunk.words === undefined) {
    const oldText = hunk.oldText === undefined ? '' : plainText(hunk.oldText);
    const newText = hunk.newText === undefined ? '' : plainText(hunk.newText);

    if (oldText.length === 0) return newText;

    if (newText.length === 0) return oldText;

    return `${oldText} → ${newText}`;
  }

  const output: string[] = [];
  let unchanged = 0;

  for (const word of hunk.words) {
    if (word.op === 'eq') {
      const available = Math.max(0, 80 - unchanged);
      const shown = word.text.slice(0, available);

      if (shown.length > 0) output.push(shown);
      unchanged += shown.length;

      if (shown.length < word.text.length) output.push('…');
      continue;
    }

    const text = plainText(word.text);

    if (word.op === 'del') output.push(`[-${text}-]`);
    else output.push(`{+${text}+}`);
  }

  return output.join('');
}

function locatorRange(locator: string | undefined): LocatorRange | undefined {
  const match = /^p(\d+)(?:\.\.p?(\d+))?$/.exec(locator ?? '');
  const startText = match?.[1];

  if (startText === undefined) return undefined;

  const start = Number(startText);
  const endText = match?.[2];
  const end = endText === undefined ? start : Number(endText);

  return { start, end };
}

function requirementRange(locator: string | undefined, text: string | undefined): LocatorRange | undefined {
  const start = locatorRange(locator)?.start;

  if (start === undefined || text === undefined) return undefined;

  return { start, end: start + text.split('\n').length - 1 };
}

function rangesOverlap(left: LocatorRange | undefined, right: LocatorRange | undefined): boolean {
  return left !== undefined && right !== undefined && left.start <= right.end && right.start <= left.end;
}

function inTableRequirement(start: string | undefined, end: string | undefined, loc: string | undefined): boolean {
  if (start === undefined || end === undefined || loc === undefined) return false;
  const rows = rowScope(start, end);

  return rows !== undefined && locatorWithinRowScope(rows, loc);
}

function requirementBodyIds(requirement: Hunk, hunks: readonly Hunk[]): string {
  const oldRange = requirementRange(requirement.oldLoc, requirement.oldText);
  const newRange = requirementRange(requirement.newLoc, requirement.newText);
  const ids: string[] = [];

  for (const hunk of hunks) {
    if (hunk.story !== 'body' || (hunk.kind !== 'paragraph' && hunk.kind !== 'cell')) continue;

    const inRows = inTableRequirement(requirement.oldLoc, requirement.oldEndLoc, hunk.oldLoc)
      || inTableRequirement(requirement.newLoc, requirement.newEndLoc, hunk.newLoc);

    if (inRows || rangesOverlap(oldRange, locatorRange(hunk.oldLoc)) || rangesOverlap(newRange, locatorRange(hunk.newLoc))) {
      ids.push(hunk.id);
    }
  }

  return ids.length === 0 ? 'none' : ids.join(', ');
}

function requirementHeading(hunk: Hunk): string {
  const text = hunk.newText ?? hunk.oldText ?? '';
  const line = text.split(/\r?\n/).find((candidate) => candidate.trim().length > 0)?.trim() ?? '';

  return line.length <= 120 ? line : `${line.slice(0, 119).trimEnd()}…`;
}

function twToken(text: string | undefined): string | undefined {
  const token = /Last\s+Modified\s+in\s+(TW\d{4})\b/i.exec(text ?? '')?.[1];

  return token === undefined ? undefined : `Tw${token.slice(2)}`;
}

function twSummary(hunk: Hunk): string {
  const oldToken = twToken(hunk.oldText);
  const newToken = twToken(hunk.newText);

  if (hunk.op === 'changed') {
    if (oldToken === undefined && newToken === undefined) return 'TW: missing (not bumped)';

    if (oldToken === undefined || newToken === undefined || oldToken === newToken) {
      return `TW: ${oldToken ?? newToken ?? 'missing'} (not bumped)`;
    }
  }

  return `TW: ${oldToken ?? '—'}→${newToken ?? '—'}`;
}

function requirementLine(hunk: Hunk, hunks: readonly Hunk[], detail: boolean): string {
  const identifier = hunk.key ?? 'unknown';
  const bodyIds = requirementBodyIds(hunk, hunks);
  const heading = singleLinePreview(requirementHeading(hunk));
  const summary = `- **${hunk.id}** ${identifier} **${hunk.op}** — ${heading} — ${twSummary(hunk)} — body hunks: ${bodyIds}`;

  if (!detail) return summary;

  return `${summary}\n  A: ${singleLinePreview(hunk.oldText ?? '—')}\n  B: ${singleLinePreview(hunk.newText ?? '—')}`;
}

function isRangeHunk(hunk: Hunk): boolean {
  return hunk.kind === 'paragraph' && (hunk.oldLoc?.includes('..') === true || hunk.newLoc?.includes('..') === true);
}

function limitRunLines(text: string): string {
  const lines = text.split(/\r?\n/);

  if (lines.length <= 3) return text;

  return `${lines.slice(0, 3).join('\n')}\n… ${lines.length - 3} more lines`;
}

function hunkLocation(hunk: Hunk): string {
  if (hunk.oldLoc === undefined) return hunk.newLoc ?? hunk.story;

  if (hunk.newLoc === undefined || hunk.oldLoc === hunk.newLoc) return hunk.oldLoc;

  return `${hunk.oldLoc}→${hunk.newLoc}`;
}

function hunkLine(hunk: Hunk, hunks: readonly Hunk[], detail: boolean): string {
  if (hunk.kind === 'requirement') return requirementLine(hunk, hunks, detail);

  const location = hunkLocation(hunk);
  const key = hunk.key === undefined ? '' : ` (${hunk.key})`;
  const facts = hunk.notes.length === 0 ? '' : ` — ${hunk.notes.join('; ')}`;
  const range = isRangeHunk(hunk);
  const content = inlineWords(hunk);
  const visibleContent = range && !detail ? limitRunLines(content) : content;

  return singleLinePreview(`- **${hunk.id}** \`${hunk.story}:${location}\` **${hunk.op}**${key}: ${visibleContent}${facts}`);
}

function countsByKindAndOp(hunks: readonly Hunk[]): string[] {
  const counts = new Map<string, number>();

  for (const hunk of hunks) counts.set(`${hunk.kind}:${hunk.op}`, (counts.get(`${hunk.kind}:${hunk.op}`) ?? 0) + 1);

  const lines = ['| Kind | Added | Removed | Changed | Moved | Total |', '|---|---:|---:|---:|---:|---:|'];

  for (const kind of KINDS) {
    let total = 0;
    const cells: string[] = [];

    for (const op of OPS) {
      const count = counts.get(`${kind}:${op}`) ?? 0;
      total += count;
      cells.push(String(count));
    }

    if (total > 0) lines.push(`| ${kind} | ${cells.join(' | ')} | ${total} |`);
  }

  if (hunks.length === 0) lines.push('| none | 0 | 0 | 0 | 0 | 0 |');
  lines.push(`| **Total** |  |  |  |  | **${hunks.length}** |`);

  return lines;
}

function addSection(lines: ReportLine[], title: string, kinds: readonly HunkKind[], hunks: readonly Hunk[], detail: boolean): void {
  lines.push({ text: `## ${title}`, hunk: false });

  for (const hunk of hunks) {
    if (kinds.includes(hunk.kind)) lines.push({ text: hunkLine(hunk, hunks, detail), hunk: true });
  }

  if (!hunks.some((hunk) => kinds.includes(hunk.kind))) lines.push({ text: '_No changes._', hunk: false });
}

function pageLines(pages: readonly PageDiff[] | undefined): ReportLine[] {
  const lines: ReportLine[] = [{ text: '## Layout — pages', hunk: false }];

  if (pages === undefined || pages.length === 0) {
    lines.push({ text: '_Page rendering was not requested._', hunk: false });

    return lines;
  }

  for (const page of pages) {
    const image = page.diffPng === undefined ? '' : ` — ${page.diffPng}`;
    const pageNumbers = `${page.leftPage ?? '—'} → ${page.rightPage ?? '—'}`;
    lines.push({ text: `- Pages ${pageNumbers} (**${page.status}**) (pixel ratio ${page.ratio})${image}`, hunk: false });
  }

  return lines;
}

function reportLines(result: DiffResult, pages: readonly PageDiff[] | undefined, detail: boolean): ReportLine[] {
  const lines: ReportLine[] = [
    { text: `# Diff: ${result.a.label} ↔ ${result.b.label}`, hunk: false },
    { text: `Profile: **${result.profile}** | View: **${result.view}**`, hunk: false },
    { text: `Identity: A {${sortedEntries(result.identityA)}} → B {${sortedEntries(result.identityB)}}`, hunk: false },
    { text: '', hunk: false },
    { text: '## Guard findings', hunk: false },
  ];

  if (result.guard.length === 0) lines.push({ text: '- None', hunk: false });

  for (const finding of result.guard) lines.push({ text: `- **${finding.severity} ${finding.code}**: ${finding.message}`, hunk: false });

  lines.push(
    { text: '', hunk: false },
    { text: '## Summary', hunk: false },
    { text: '| Document | Blocks | Tables | Requirements | Comments | Open comments | Revisions | Fields | Sections | Media |', hunk: false },
    { text: '|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|', hunk: false },
    { text: `| A | ${result.a.blocks} | ${result.a.tables} | ${result.a.requirements} | ${result.a.comments} | ${result.a.openComments} | ${result.a.revisions} | ${result.a.fields} | ${result.a.sections} | ${result.a.media} |`, hunk: false },
    { text: `| B | ${result.b.blocks} | ${result.b.tables} | ${result.b.requirements} | ${result.b.comments} | ${result.b.openComments} | ${result.b.revisions} | ${result.b.fields} | ${result.b.sections} | ${result.b.media} |`, hunk: false },
    ...countsByKindAndOp(result.hunks).map((text) => ({ text, hunk: false })),
  );

  addSection(lines, 'Requirements', ['requirement'], result.hunks, detail);
  addSection(lines, 'Body and stories', ['paragraph'], result.hunks, detail);
  addSection(lines, 'Tables and rows', ['table', 'row', 'cell'], result.hunks, detail);
  addSection(lines, 'Comments', ['comment'], result.hunks, detail);

  addSection(lines, 'Tracked changes', ['revision'], result.hunks, detail);
  addSection(lines, 'Layout — sections', ['section'], result.hunks, detail);
  lines.push(...pageLines(pages));
  addSection(lines, 'Metadata', ['metadata'], result.hunks, detail);
  addSection(lines, 'Package', ['media', 'part'], result.hunks, detail);

  return lines;
}

function physicalLines(lines: readonly ReportLine[]): ReportLine[] {
  const result: ReportLine[] = [];

  for (const line of lines) {
    const textLines = line.text.split('\n');

    for (let index = 0; index < textLines.length; index += 1) {
      result.push({ text: textLines[index] ?? '', hunk: line.hunk && index === 0 });
    }
  }

  return result;
}

export function formatDiffMarkdown(result: DiffResult, detail: boolean, maxLines: number, pages: readonly PageDiff[] | undefined): string {
  const lines = physicalLines(reportLines(result, pages, detail));

  if (detail || lines.length <= maxLines) return lines.map((line) => line.text).join('\n');

  const shown = lines.slice(0, Math.max(0, maxLines - 1));
  let shownHunks = 0;

  for (const line of shown) if (line.hunk) shownHunks += 1;

  const remaining = result.hunks.length - shownHunks;
  shown.push({
    text: `… ${Math.max(0, remaining)} more hunks (use --detail or --format json)`,
    hunk: false,
  });

  return shown.map((line) => line.text).join('\n');
}
