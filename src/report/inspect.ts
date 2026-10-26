import type { DocSummary } from '../diff/types.ts';
import type { Block, DocModel, Story, View } from '../model/types.ts';
import type { Profile } from '../profiles/types.ts';
import { rowsInView } from '../diff/row-view.ts';
import { blocksInView } from '../diff/blocks.ts';

export interface InspectTable {
  readonly loc: string;
  readonly rows: number;
  readonly columns: number;
  readonly keyedRows: number;
  readonly unkeyedRows: number;
  readonly duplicateKeys: number;
}

export interface InspectStory {
  readonly id: string;
  readonly kind: string;
  readonly part: string;
  readonly blocks: number;
  readonly tables: readonly InspectTable[];
}

export interface InspectRequirement {
  readonly id: string;
  readonly variant: string | undefined;
  readonly startLoc: string;
  readonly endLoc: string;
  readonly lastModified: string | undefined;
  readonly text: string;
}

export interface InspectResult {
  readonly label: string;
  readonly profile: string;
  readonly view: View;
  readonly summary: DocSummary;
  readonly stories: readonly InspectStory[];
  readonly requirements: readonly InspectRequirement[];
  readonly comments: DocModel['comments'];
  readonly fields: DocModel['fields'];
  readonly identity: Record<string, string>;
  readonly metadata: {
    readonly core: Record<string, string>;
    readonly app: Record<string, string>;
    readonly custom: Record<string, string>;
    readonly customXmlParts: readonly string[];
  };
}

function mapObject(values: ReadonlyMap<string, string>): Record<string, string> {
  const sorted = [...values.keys()].sort();
  const entries: [string, string][] = [];

  for (const key of sorted) entries.push([key, values.get(key) ?? '']);

  return Object.fromEntries(entries);
}

function tablesInBlocks(blocks: readonly Block[], profile: Profile, view: View, output: InspectTable[]): void {
  for (const block of blocks) {
    if (block.kind !== 'tbl') continue;

    const rows = rowsInView(block, view);
    const keys = new Set<string>();
    let keyedRows = 0;
    let duplicateKeys = 0;

    for (const row of rows) {
      const key = profile.rowKey(block, row, view);

      if (key === undefined) continue;
      keyedRows += 1;

      if (keys.has(key)) duplicateKeys += 1;
      else keys.add(key);
    }

    output.push({
      loc: block.loc,
      rows: rows.length,
      columns: block.grid.length,
      keyedRows,
      unkeyedRows: rows.length - keyedRows,
      duplicateKeys,
    });

    for (const row of rows) {
      for (const cell of row.cells) tablesInBlocks(cell.blocks, profile, view, output);
    }
  }
}

function inspectStory(story: Story, profile: Profile, view: View): InspectStory {
  const tables: InspectTable[] = [];
  tablesInBlocks(story.blocks, profile, view, tables);

  return {
    id: story.id,
    kind: story.kind,
    part: story.part,
    blocks: blocksInView(story.blocks, view).length,
    tables,
  };
}

export function buildInspectResult(model: DocModel, profile: Profile, view: View, label: string, summary: DocSummary): InspectResult {
  const requirements: InspectRequirement[] = [];

  for (const requirement of profile.requirements(model, view)) {
    requirements.push({
      id: requirement.id,
      variant: requirement.variant,
      startLoc: requirement.startLoc,
      endLoc: requirement.endLoc,
      lastModified: requirement.lastModified,
      text: requirement.text(view),
    });
  }

  const stories: InspectStory[] = [];

  for (const story of model.stories) stories.push(inspectStory(story, profile, view));

  return {
    label,
    profile: profile.name,
    view,
    summary,
    stories,
    requirements,
    comments: model.comments,
    fields: model.fields,
    identity: mapObject(profile.identity(model)),
    metadata: {
      core: mapObject(model.metadata.core),
      app: mapObject(model.metadata.app),
      custom: mapObject(model.metadata.custom),
      customXmlParts: [...model.metadata.customXmlParts].sort(),
    },
  };
}

function markdownLines(result: InspectResult): string[] {
  const lines = [
    `# Inspect: ${result.label}`,
    `Profile: **${result.profile}** | View: **${result.view}**`,
    '',
    '## Summary',
    '| Blocks | Tables | Requirements | Comments | Open comments | Revisions | Fields | Sections | Media |',
    '|---:|---:|---:|---:|---:|---:|---:|---:|---:|',
    `| ${result.summary.blocks} | ${result.summary.tables} | ${result.summary.requirements} | ${result.summary.comments} | ${result.summary.openComments} | ${result.summary.revisions} | ${result.summary.fields} | ${result.summary.sections} | ${result.summary.media} |`,
    '',
    '## Stories and tables',
  ];

  for (const story of result.stories) {
    lines.push(`### ${story.kind} — ${story.id} (${story.part})`);
    lines.push(`Blocks: ${story.blocks}; tables: ${story.tables.length}`);

    for (const table of story.tables) {
      lines.push(`- Table ${table.loc}: ${table.rows} rows × ${table.columns} columns; ${table.keyedRows} keyed, ${table.unkeyedRows} unkeyed, ${table.duplicateKeys} duplicate keys`);
    }
  }

  lines.push('', '## Requirements');

  if (result.requirements.length === 0) lines.push('_None found._');

  for (const requirement of result.requirements) {
    const variant = requirement.variant === undefined ? '' : ` (${requirement.variant})`;
    const modified = requirement.lastModified === undefined ? '' : ` — last modified: ${requirement.lastModified}`;
    lines.push(`- **${requirement.id}${variant}** \`${requirement.startLoc}–${requirement.endLoc}\`${modified}: ${requirement.text.replace(/\s+/g, ' ').trim()}`);
  }

  lines.push('', '## Comments');

  if (result.comments.length === 0) lines.push('_None found._');

  for (const comment of result.comments) {
    const state = comment.done ? 'done' : 'open';
    const anchor = comment.anchorLoc === undefined ? 'unanchored' : comment.anchorLoc;
    lines.push(`- ${comment.id} (${state}, ${comment.author}, ${anchor}): ${comment.text.replace(/\s+/g, ' ').trim()}`);
  }

  lines.push('', '## Fields');

  if (result.fields.length === 0) lines.push('_None found._');

  for (const field of result.fields) lines.push(`- ${field.loc} [${field.part}] ${field.instr} → ${field.result}`);

  lines.push('', '## Identity and metadata', '### Identity');

  for (const [key, value] of Object.entries(result.identity)) lines.push(`- ${key}: ${value}`);

  if (Object.keys(result.identity).length === 0) lines.push('- None found');

  for (const [group, values] of Object.entries(result.metadata)) {
    if (Array.isArray(values)) {
      lines.push(`### ${group}`, ...(values.length === 0 ? ['- None'] : values.map((value) => `- ${value}`)));
      continue;
    }

    lines.push(`### ${group}`);
    const entries = Object.entries(values);

    if (entries.length === 0) lines.push('- None');

    for (const [key, value] of entries) lines.push(`- ${key}: ${value}`);
  }

  return lines;
}

export function formatInspectMarkdown(result: InspectResult, detail: boolean, maxLines: number): string {
  const lines = markdownLines(result);

  if (detail || lines.length <= maxLines) return lines.join('\n');

  const visible = lines.slice(0, Math.max(0, maxLines - 1));
  visible.push(`… ${lines.length - visible.length} more lines (use --detail or --format json)`);

  return visible.join('\n');
}

export function formatInspectJson(result: InspectResult): string {
  return JSON.stringify(result, null, 2);
}
