import { DocxError } from '../../errors.ts';
import type { DocModel } from '../../model/types.ts';
import type { Splice } from '../../xml/index.ts';
import { applySplices, escapeAttr, parseXml } from '../../xml/index.ts';
import { PatchSession } from '../session.ts';
import type { ImportState } from './state.ts';
import { isRelationshipNamespace, visitElements } from './xml.ts';

export function relativePart(owner: string, target: string): string {
  const ownerParts = owner.split('/');
  ownerParts.pop();
  const targetParts = target.split('/');
  let common = 0;

  while (common < ownerParts.length && common < targetParts.length && ownerParts[common]?.toLowerCase() === targetParts[common]?.toLowerCase()) common += 1;

  return [...ownerParts.slice(common).map(() => '..'), ...targetParts.slice(common)].join('/');
}

export function uniquePartName(sourcePart: string, target: DocModel, state: ImportState): string {
  const slash = sourcePart.lastIndexOf('/');
  const directory = slash < 0 ? '' : sourcePart.slice(0, slash + 1);
  const filename = slash < 0 ? sourcePart : sourcePart.slice(slash + 1);
  const extensionIndex = filename.lastIndexOf('.');
  const stem = extensionIndex < 0 ? filename : filename.slice(0, extensionIndex);
  const extension = extensionIndex < 0 ? '' : filename.slice(extensionIndex);
  let index = 1;

  for (;;) {
    const candidate = `${directory}${stem}-copy${index}${extension}`;

    if (!target.pkg.has(candidate) && !state.createdParts.has(candidate.toLowerCase())) {
      state.createdParts.add(candidate.toLowerCase());

      return candidate;
    }

    index += 1;
  }
}

function isMediaPart(part: string, contentType: string | undefined): boolean {
  return contentType?.toLowerCase().startsWith('image/') === true || /(?:^|\/)media\//iu.test(part);
}

export function rewriteRelationships(
  bytes: Uint8Array,
  source: DocModel,
  session: PatchSession,
  sourcePart: string,
  targetPart: string,
  state: ImportState,
  opIndex: number,
  opName: string,
): Uint8Array {
  const document = parseXml(bytes);
  const splices: Splice[] = [];

  visitElements(document.root, (element) => {
    for (const attribute of element.attrs) {
      if (!isRelationshipNamespace(attribute.ns)
        || (attribute.local !== 'id' && attribute.local !== 'embed' && attribute.local !== 'link' && attribute.local !== 'pict')) continue;

      const targetId = importRelationship(source, session, sourcePart, targetPart, attribute.value, state, opIndex, opName);
      splices.push({ start: attribute.start, end: attribute.end, insert: `${attribute.name}="${escapeAttr(targetId)}"` });
    }
  });

  return splices.length === 0 ? bytes : applySplices(bytes, splices.sort((left, right) => left.start - right.start || left.end - right.end));
}

function importRelationship(
  source: DocModel,
  session: PatchSession,
  sourcePart: string,
  targetPart: string,
  relationshipId: string,
  state: ImportState,
  opIndex: number,
  opName: string,
): string {
  const cacheKey = `${sourcePart}\u0000${targetPart}\u0000${relationshipId}`;
  const cached = state.copiedRelationships.get(cacheKey);

  if (cached !== undefined) return cached;

  const relationship = source.pkg.rels(sourcePart).find((item) => item.id === relationshipId);

  if (relationship === undefined) {
    throw new DocxError('CORRUPT_ZIP', `Relationship ${relationshipId} from ${sourcePart} is missing.`);
  }

  if (relationship.external) {
    const id = session.addRelationship(targetPart, relationship.type, relationship.target, true, opIndex, opName);
    state.copiedRelationships.set(cacheKey, id);

    return id;
  }

  const sourceTarget = relationship.part;

  if (sourceTarget === undefined) {
    throw new DocxError('CORRUPT_ZIP', `Internal relationship ${relationshipId} from ${sourcePart} has no target part.`);
  }

  const copiedTarget = importPart(source, session, sourceTarget, state, opIndex, opName);
  const id = session.addRelationship(targetPart, relationship.type, relativePart(targetPart, copiedTarget), false, opIndex, opName);
  state.copiedRelationships.set(cacheKey, id);

  return id;
}

function importPart(source: DocModel, session: PatchSession, sourcePart: string, state: ImportState, opIndex: number, opName: string): string {
  const existing = state.copiedParts.get(sourcePart);

  if (existing !== undefined) return existing;

  const contentType = source.pkg.contentType(sourcePart);
  const media = isMediaPart(sourcePart, contentType);
  const sha = media ? source.pkg.sha256(sourcePart) : undefined;

  if (sha !== undefined) {
    const cached = state.mediaByHash.get(sha);

    if (cached !== undefined) {
      state.copiedParts.set(sourcePart, cached);

      return cached;
    }

    for (const targetPart of session.pkg.partNames) {
      if (!isMediaPart(targetPart, session.pkg.contentType(targetPart))) continue;

      if (session.pkg.sha256(targetPart) === sha) {
        state.mediaByHash.set(sha, targetPart);
        state.copiedParts.set(sourcePart, targetPart);

        return targetPart;
      }
    }
  }

  const targetPart = uniquePartName(sourcePart, session.target, state);
  state.copiedParts.set(sourcePart, targetPart);

  const sourceBytes = source.pkg.bytes(sourcePart);
  const isXml = sourcePart.toLowerCase().endsWith('.xml') || sourcePart.toLowerCase().endsWith('.vml');
  const bytes = isXml ? rewriteRelationships(sourceBytes, source, session, sourcePart, targetPart, state, opIndex, opName) : sourceBytes;

  session.addPart(targetPart, bytes);
  session.addOverride(targetPart, contentType ?? 'application/octet-stream', opIndex, opName);

  if (sha !== undefined) state.mediaByHash.set(sha, targetPart);

  return targetPart;
}

