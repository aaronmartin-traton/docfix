import type { Block, DocModel, View } from '../model/types.ts';
import type { Profile } from '../profiles/types.ts';
import type { DocSummary } from './types.ts';
import { blocksInView } from './blocks.ts';
import { rowsInView } from './row-view.ts';

interface Counts {
  blocks: number;
  tables: number;
}

function countBlocks(blocks: readonly Block[], counts: Counts, view: View): void {
  for (const block of blocksInView(blocks, view)) {
    counts.blocks += 1;

    if (block.kind !== 'tbl') continue;
    counts.tables += 1;

    for (const row of rowsInView(block, view)) {
      for (const cell of row.cells) countBlocks(cell.blocks, counts, view);
    }
  }
}

export function summarize(model: DocModel, profile: Profile, view: View, label: string): DocSummary {
  const counts: Counts = { blocks: 0, tables: 0 };

  for (const story of model.stories) countBlocks(story.blocks, counts, view);

  let openComments = 0;

  for (const comment of model.comments) if (!comment.done) openComments += 1;

  return {
    label,
    blocks: counts.blocks,
    tables: counts.tables,
    requirements: profile.requirements(model, view).length,
    comments: model.comments.length,
    openComments,
    revisions: model.revisions.ins + model.revisions.del + model.revisions.moveFrom + model.revisions.moveTo + model.revisions.rPrChange + model.revisions.pPrChange + model.revisions.tblChange,
    fields: model.fields.length,
    sections: model.sections.length,
    media: model.media.length,
  };
}
