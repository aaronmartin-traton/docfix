import type { DocModel } from '../../model/types.ts';
import type { XmlElement } from '../../xml/index.ts';
import { NS } from '../../xml/index.ts';
import type { PatchContext } from '../text.ts';
import { PatchSession } from '../session.ts';
import type { ImportState } from './state.ts';
import { addParaIds, bookmarkChanges, trackedImport } from './marks.ts';
import { importNumbering, importStyles } from './definitions.ts';
import { rewriteRelationships } from './relationships.ts';
import { decoder, encoder, ensureFragmentNamespaces, hiddenBookmarkIds, renderNormalized } from './xml.ts';

export function transformedBlock(
  block: XmlElement,
  source: DocModel,
  sourcePart: string,
  targetPart: string,
  session: PatchSession,
  context: PatchContext,
  tracked: boolean,
  state: ImportState,
  opIndex: number,
  opName: string,
): string {
  const sourceDocument = source.pkg.xml(sourcePart);
  const normalized = renderNormalized(block, sourceDocument, hiddenBookmarkIds(block));
  let fragment = ensureFragmentNamespaces(block, normalized);
  fragment = decoder.decode(rewriteRelationships(encoder.encode(fragment), source, session, sourcePart, targetPart, state, opIndex, opName));
  fragment = importStyles(fragment, source, session, state, opIndex, opName);
  fragment = importNumbering(fragment, source, session, state, opIndex, opName);
  fragment = bookmarkChanges(fragment, session, state);
  fragment = addParaIds(fragment, session, session.hasRootNamespace(targetPart, 'w14', NS.w14));

  if (tracked) fragment = trackedImport(fragment, session, context);

  return fragment;
}

